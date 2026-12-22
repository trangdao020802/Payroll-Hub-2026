import assert from "node:assert/strict";
import test from "node:test";
import { calculateTimesheet } from "../src/app/workers/timesheet.worker";
import { DEFAULT_SALARY_SCALES, TASK_COLUMNS } from "../src/app/constants/timesheet-logic";
import { parseDurationHours, parseTimeStrToHours } from "../src/app/lib/utils/data-utils";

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

test("SDN scales pay admin hours at 20,000, as the rate table shows", () => {
  for (const scale of ["SDN1", "SDN2", "SDN3", "SDN7"]) {
    assert.equal(DEFAULT_SALARY_SCALES[scale].ad, 20000, scale);
    const { paid, employee, center } = calculate([shift("Meeting/ Training", 5)], {
      salaryScaleData: [{ ID: "001099000001", "Full name": "Nguyen Van An", "Salary Scale": scale }],
    });
    assert.deepEqual([paid, employee.totalSalary, center.totalSalary], [40000, 40000, 40000], scale);
  }
});
