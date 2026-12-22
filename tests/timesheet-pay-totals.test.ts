import assert from "node:assert/strict";
import test from "node:test";
import { calculateTimesheet } from "../src/app/workers/timesheet.worker";
import { DEFAULT_SALARY_SCALES, TASK_COLUMNS } from "../src/app/constants/timesheet-logic";
import { parseDurationHours, parseTimeStrToHours } from "../src/app/lib/utils/data-utils";
import { collectMissingRates } from "../src/app/lib/utils/missing-rates";

const shift = (type: string, day: number, extra: Record<string, unknown> = {}) => ({
  ID: "001099000001", "Full name": "Nguyen Van An", Date: `${String(day).padStart(2, "0")}/12/2026`, Type: type,
  From: "08:00", To: "10:00", Center: "HN0017.HNI", Class: "HNI-PRI1-0001", ...extra,
});

function calculate(rosterData: Record<string, unknown>[], extra: Record<string, unknown> = {}) {
  const result = calculateTimesheet({
    rosterData, staffData: [], cacheData: [], fromDateStr: "2026-12-01", toDateStr: "2026-12-31",
    salaryScaleData: [{ ID: "001099000001", "Full name": "Nguyen Van An", "Salary Scale": "S1" }],
    appData: {}, preferredYear: 2026, checkTAsMap: {}, classSizeMap: {}, TASK_COLUMNS, ...extra,
  });
  assert.equal(result.error, undefined);
  const paid = result.processedRosterData.reduce((sum: number, row: { payment: number }) => sum + row.payment, 0);
  return { paid, employee: result.employeeSummary[0], center: result.centerSummary[0], rows: result.processedRosterData };
}

const CHARGES = ["chargeLxo", "chargeEc", "chargePtDemo", "chargeMktLocal", "chargeOther", "chargeRenewalProjects",
  "chargeDiscoveryCamp", "chargeSummerOuting", "chargeSummerInstructors", "chargeExtraSummerInstructors"];

test("a type that is not in the list is paid once", () => {
  const { employee, center, paid } = calculate([shift("Meeting", 5)]);
  assert.equal(paid, 40000);
  assert.equal(employee.adminHours, 2);
  assert.equal(employee.totalSalary, 40000);
  assert.equal(center.totalSalary, 40000);
});

test("every type is paid the same in its row, the employee total and the charges", () => {
  for (const type of Object.keys(TASK_COLUMNS)) {
    const { employee, paid } = calculate([shift(type, 5)]);
    const charged = CHARGES.reduce((sum, key) => sum + employee[key], 0);
    // ATLS, club and parent meeting keep the existing half-hour deduction at the admin rate.
    assert.equal(employee.totalSalary, Math.round(paid - employee.deductionHours * 20000), type);
    assert.equal(charged, employee.totalSalary, type);
  }
});

test("rates edited in Type Rates reach the employee and center totals", () => {
  const roster = [shift("Meeting/ Training", 5), shift("Summer", 6), shift("In-class", 7), shift("Meeting", 8)];
  for (const [rates, expected] of [
    [{}, 40000 + 58948 + 66000 + 40000],
    [{ customSalaryRates: { S1: { ac: 35000, ad: 25000, summer: 40000 } } }, 50000 + 80000 + 70000 + 50000],
    [{ customTypeRates: { meetingTraining: 30000, summer: 50000, meeting: 22000 } }, 60000 + 100000 + 66000 + 44000],
  ] as const) {
    const { paid, employee, center } = calculate(roster, rates);
    assert.equal(paid, expected);
    assert.equal(employee.totalSalary, expected);
    assert.equal(center.totalSalary, expected);
  }
});

test("an unreadable hours cell does not wipe the employee's pay", () => {
  const { employee } = calculate([shift("Meeting", 5), shift("Meeting", 6, { From: "", To: "", Duration: "-" })]);
  assert.equal(employee.totalSalary, 40000);
  assert.equal(employee.totalHours, 2);
});

test("hours written the Vietnamese way are read in full", () => {
  assert.equal(parseTimeStrToHours("9h"), 9);
  assert.equal(parseTimeStrToHours("11h30"), 11.5);
  assert.equal(parseTimeStrToHours("9 giờ 15"), 9.25);
  assert.equal(parseTimeStrToHours("09:00 PM"), 21);
  assert.equal(parseTimeStrToHours("abc"), 0);
  assert.equal(parseDurationHours("1h30"), 1.5);
  assert.equal(parseDurationHours("1:30"), 1.5);
  assert.equal(parseDurationHours("1,5"), 1.5);
  assert.equal(parseDurationHours("-"), 0);
  assert.equal(calculate([shift("Meeting", 5, { From: "9h", To: "11h30" })]).employee.totalSalary, 50000);
  assert.equal(calculate([shift("Meeting", 5, { From: "sáng", To: "trưa", Duration: "2" })]).employee.totalSalary, 40000);
});

test("one unreadable end of a shift does not turn into hours from midnight", () => {
  const hours = (extra: Record<string, unknown>) => calculate([shift("Meeting", 5, extra)]).employee.totalHours;
  assert.equal(hours({ From: "-", To: "11:00", Duration: "2" }), 2);
  assert.equal(hours({ From: "09:00", To: "?", Duration: "1h30" }), 1.5);
  assert.equal(hours({ From: "00:00", To: "02:00" }), 2);
  assert.equal(hours({ From: "22:00", To: "00:00" }), 2);
});

const onScale = (scale: string) => ({ salaryScaleData: [{ ID: "001099000001", "Full name": "Nguyen Van An", "Salary Scale": scale }] });

test("default rates are the company rate table; 0 is a blank cell", () => {
  const rates = Object.fromEntries(Object.entries(DEFAULT_SALARY_SCALES)
    .map(([code, rate]) => [code, [rate.ac, rate.ad, rate.summer, rate.outing, rate.summerInstructors]]));
  const seasonal = [29474, 26316, 150000];
  assert.deepEqual(rates, {
    S1: [33000, 20000, ...seasonal], S2: [36000, 20000, ...seasonal], S3: [40000, 20000, ...seasonal],
    S4: [45000, 20000, ...seasonal], S5: [50000, 20000, ...seasonal], S6: [53000, 20000, ...seasonal],
    S7: [20000, 20000, 0, 0, 0], "S-CORP": [85714, 0, 0, 0, 0],
    SDN1: [32000, 18000, ...seasonal], SDN2: [36000, 18000, ...seasonal], SDN3: [40000, 18000, ...seasonal],
    SDN7: [20000, 20000, 0, 0, 0],
  });
});

test("rows and totals pay the rate of the person's scale", () => {
  for (const [scale, type, expected] of [
    ["SDN1", "Meeting/ Training", 36000], ["SDN7", "Meeting/ Training", 40000], ["SDN2", "In-class", 72000],
    ["S-Corp", "In-class", 171428], ["S7", "In-class", 40000], ["S1", "Summer", 58948],
  ] as const) {
    const { paid, employee, center } = calculate([shift(type, 5)], onScale(scale));
    assert.deepEqual([paid, employee.totalSalary, center.totalSalary], [expected, expected, expected], `${scale} ${type}`);
    assert.deepEqual(collectMissingRates([employee]), [], `${scale} ${type}`);
  }
});

test("hours whose scale has no rate are paid 0 and reported, not paid at another scale's rate", () => {
  const at = (type: string, day: number, center: string) => shift(type, day, { center });
  const { employeeSummary, processedRosterData } = calculateTimesheet({
    rosterData: [at("Meeting/ Training", 5, "HN0017.HNI"), at("Meeting/ Training", 6, "HN0017.HNI"), at("In-class", 7, "HN0017.HNI"), at("Meeting/ Training", 8, "BN0001.LTT")],
    staffData: [], cacheData: [], fromDateStr: "2026-12-01", toDateStr: "2026-12-31", appData: {},
    preferredYear: 2026, checkTAsMap: {}, classSizeMap: {}, TASK_COLUMNS, ...onScale("S-Corp"),
  });
  assert.equal(processedRosterData.reduce((sum: number, row: { payment: number }) => sum + row.payment, 0), 171428);
  assert.deepEqual(employeeSummary.map((row: { center: string; totalHours: number; totalSalary: number }) => [row.center, row.totalHours, row.totalSalary]),
    [["HN0017.HNI", 6, 171428], ["BN0001.LTT", 2, 0]]);
  assert.deepEqual(collectMissingRates(employeeSummary), [
    { employeeId: "001099000001", fullName: "Nguyen Van An", scale: "S-CORP", type: "Meeting/ Training", hours: 6 },
  ]);
  assert.equal(collectMissingRates([calculate([shift("Summer", 5)], onScale("S7")).employee])[0].type, "Summer");
});

test("a rate set in Type Rates pays hours that had none", () => {
  const extra = { ...onScale("S-Corp"), customSalaryRates: { "S-CORP": { ac: 85714, ad: 25000, summer: 0, outing: 0, summerInstructors: 0 } } };
  const { employee } = calculate([shift("Meeting/ Training", 5)], extra);
  assert.equal(employee.totalSalary, 50000);
  assert.deepEqual(collectMissingRates([employee]), []);
  assert.equal(calculate([shift("Summer", 5)], { ...onScale("S7"), customTypeRates: { summer: 30000 } }).employee.totalSalary, 60000);
});
