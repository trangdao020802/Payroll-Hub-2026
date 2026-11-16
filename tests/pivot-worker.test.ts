import assert from "node:assert/strict";
import test from "node:test";
import * as XLSX from "xlsx";
import {
  applyPivotMktTypeCache, buildPivotFromAppData, extractPivotMktTypeData,
  getPivotRowTotal, getPivotSourceKeys, omitPivotMonths,
  refreshPivotRosterCache, reuseUnchangedPivotMonths, updatePivotMktTypeCache,
} from "../src/app/lib/utils/pivot-utils";
import { grossPayRowVisible } from "../src/app/lib/utils/gross-pay";
import { processExcelData } from "../src/app/workers/pivot.worker";

function workbookFile(name: string, sheetName: string, rows: (string | number)[][]) {
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(rows), sheetName);
  return { name, buffer: XLSX.write(workbook, { bookType: "xlsx", type: "array" }) as ArrayBuffer };
}

test("Pivot worker aggregates MKT roster task aliases and excludes adjustments", () => {
  const result = processExcelData([workbookFile("NORTH.MKT.xlsx", "ROSTER", [
    ["CENTER", "TYPE", "DURATION"],
    ["Ocean Park", "LPAR", 2],
    ["Ocean Park", "LPAR01 - support", 1],
    ["Ocean Park", "ADD", 10],
    ["Ocean Park", "CANCEL", 10],
  ])]);
  assert.deepEqual(result.logs, []);
  assert.deepEqual(result.typeColumns, ["LPAR01"]);
  assert.deepEqual(result.groupedData, { AHN: { "HN0027.OPK": { LPAR01: 60000 } } });
});

test("Pivot worker normalizes charge columns including bonus", () => {
  const result = processExcelData([workbookFile("NORTH.xlsx", "Sheet1", [
    ["CENTER", "CHARGE TO LXO", "CHARGE TO BONUS", "CHARGE TO ADD", "TOTAL PAYMENT"],
    ["Ocean Park", 100000, 20000, 999999, 120000],
    ["Ocean Park", 50000, 10000, 999999, 60000],
  ])]);
  assert.deepEqual(result.logs, []);
  assert.deepEqual(result.typeColumns, ["EXTRA SUMMER INSTRUCTORS", "LXO"]);
  assert.deepEqual(result.groupedData, { AHN: { "HN0027.OPK": { LXO: 150000, "EXTRA SUMMER INSTRUCTORS": 30000 } } });
});

test("Pivot worker groups Total Payment by normalized type without charge columns", () => {
  const result = processExcelData([workbookFile("NORTH.xlsx", "Sheet1", [
    ["CENTER", "TYPE", "TOTAL PAYMENT"],
    ["Ocean Park", "LDEM", 50000],
    ["Ocean Park", "LDEM01", 30000],
    ["Ocean Park", "CANCEL", 90000],
  ])]);
  assert.deepEqual(result.logs, []);
  assert.deepEqual(result.typeColumns, ["LDEM01"]);
  assert.deepEqual(result.groupedData, { AHN: { "HN0027.OPK": { LDEM01: 80000 } } });
});

test("Pivot replacement and deletion match month and year without adding prior snapshots", () => {
  const prior = { AHN: { "HN0027.OPK": {
    "08/2026": { LXO: 150000, LPAR01: 90000 },
    "09.2026": { LXO: 120000, LPAR01: 10000 },
    "08.2025": { LXO: 110000, LPAR01: 30000 },
  } } };
  const replacement = { AHN: { "HN0027.OPK": { "2026-08": { LPAR01: 60000 } } } };
  const first = updatePivotMktTypeCache(extractPivotMktTypeData(prior), replacement, ["LPAR01"], ["08.2026"], true);
  const retry = updatePivotMktTypeCache(first, replacement, ["LPAR01"], ["8-2026"], true);
  const result = applyPivotMktTypeCache(prior, retry, ["08.2026"]);
  const months = result.AHN["HN0027.OPK"];
  assert.deepEqual(retry.groupedData, first.groupedData);
  assert.deepEqual(retry.manualMonths, ["08.2026"]);
  assert.equal(months["08/2026"].LXO, 150000);
  assert.equal(months["08/2026"].LPAR01, 60000);
  assert.equal(months["08.2026"], undefined);
  assert.deepEqual(omitPivotMonths(result, ["2026-08"]), { AHN: { "HN0027.OPK": {
    "09.2026": { LXO: 120000, LPAR01: 10000 },
    "08.2025": { LXO: 110000, LPAR01: 30000 },
  } } });
  assert.equal(prior.AHN["HN0027.OPK"]["08/2026"].LPAR01, 90000);

  const roster = (source: string, month: string, durationHours: number) => ({
    _sourceFile: source, month, l07: "HN0027.OPK", type: "LPAR01", durationHours,
  });
  const legacy = buildPivotFromAppData([], [], [
    roster("older.xlsx", "8/2026", 5),
    roster("other year.xlsx", "08.2025", 3),
    roster("replacement.xlsx", "08.2026", 1),
    roster("replacement.xlsx", "08.2026", 2),
  ], "09.2026");
  assert.equal(legacy.groupedData.AHN["HN0027.OPK"]["08.2026"].LPAR01, 60000);
  assert.equal(legacy.groupedData.AHN["HN0027.OPK"]["08.2025"].LPAR01, 60000);
});

test("Master Pivot uses the reported Gross Pay amount, including zero and grouped currency strings", () => {
  const period = "10.2026";
  const center = "HN0027.OPK";
  const row = { "Tháng báo cáo": "Tháng 10 2026", _fileMonth: "09.2026", Business: "AHN", L07: center };
  const pivot = buildPivotFromAppData([
    { ...row, "ID Number": "1", "TOTAL PAYMENT": "1.254.600", "CHARGE TO LXO": "1,000,000", "CHARGE TO OTHER": 100000 },
    { ...row, "ID Number": "2", "TOTAL PAYMENT": 0, "Payment Amount": 900000, "CHARGE TO LXO": 50000 },
    { ...row, "ID Number": "3", "CHARGE TO LXO": 10000 },
    { ...row, "ID Number": "4", L07: "", "TOTAL PAYMENT": "(33.500)" },
    { ...row, "ID Number": "5", _isSubtotal: true, "TOTAL PAYMENT": 1254600 },
    { ...row, "ID Number": "", "TOTAL PAYMENT": 200000 },
  ].filter(grossPayRowVisible), [], [], "09.2026");
  assert.deepEqual(Object.keys(pivot.groupedData.AHN), [center, "UNKNOWN"]);
  const centerAmounts = pivot.groupedData.AHN[center][period];
  assert.deepEqual(pivot.typeColumns, ["LXO", "OTHER", "UNSPECIFIED"]);
  assert.equal(centerAmounts.LXO, 1060000);
  assert.equal(centerAmounts.OTHER, 100000);
  assert.equal(getPivotRowTotal(centerAmounts), 1254600);
  assert.equal(getPivotRowTotal(pivot.groupedData.AHN.UNKNOWN[period]), -33500);
});

test("Pivot allocates MKT by employee even when a region differs and keeps unrelated Gross Pay charges", () => {
  const month = "10.2026";
  const grossRow = (id: string, business: string, L07: string, amount: number) => ({
    "ID Number": id, Business: business, L07, "Tháng báo cáo": month, "TOTAL PAYMENT": amount,
  });
  const grossRows = [
    { ...grossRow("1", "AHN", "HN0027.OPK", 70000), LPAR01: 40000, "CHARGE TO LXO": 30000 },
    { ...grossRow("2", "AHN", "MKT HN", 50000), "CHARGE TO OTHER": 40000, "CHARGE TO LXO": 10000 },
    { ...grossRow("3", "AHN", "MKT LOCAL NORTH", 20000), "CHARGE TO OTHER": 20000 },
    { ...grossRow("4", "AHN", "MKT LOCAL NORTH", 40000), _rawAE: "NTW" },
    { ...grossRow("5", "APT", "MKT LOCAL NORTH_PT", 30000), "Charge MKT Local": 30000 },
  ];
  const roster = [
    { _sourceFile: "old.xlsx", month, employeeId: 2, chargeToCenterMkt: "Ocean Park", durationHours: 8, type: "LPAR" },
    { _sourceFile: "latest.xlsx", month, employeeId: 2, l07: "MKT LOCAL NORTH", Class: "Ocean Park", durationHours: 2, type: "LPAR" },
    { _sourceFile: "latest.xlsx", month, employeeId: 3, chargeToCenterMkt: "Hai Phong", durationHours: 3, type: "LDEM" },
    { _sourceFile: "latest.xlsx", month, employeeId: 4, chargeToCenterMkt: "NTW", durationHours: 2, type: "LPAR" },
  ];
  const savedRoster = refreshPivotRosterCache(extractPivotMktTypeData(), roster, month);
  const pivot = buildPivotFromAppData(grossRows, [], [], month, { savedRoster });
  assert.equal(pivot.groupedData.AHN["HN0027.OPK"][month].LPAR01, 80000);
  assert.equal(pivot.groupedData.AHN.NTW[month].LPAR01, 40000);
  assert.equal(getPivotRowTotal(pivot.groupedData.AHN.NTW[month]), 40000);
  assert.equal(pivot.groupedData.AHP["Hai Phong"][month].LDEM01, 60000);
  assert.equal(getPivotRowTotal(pivot.groupedData.AHN["MKT HN"][month]), 10000);
  assert.equal(pivot.groupedData.AHN["MKT HN"][month].OTHER, undefined);
  assert.equal(getPivotRowTotal(pivot.groupedData.APT["MKT LOCAL NORTH_PT"][month]), 30000);
  assert.deepEqual(pivot.mktReconciliation[month], {
    grossPay: 130000, roster: 140000, pendingGrossPay: 30000, mismatchedEmployees: 2,
  });
});

test("NTW uses the Roster amount and reports the mismatch separately from Pivot amounts", () => {
  const month = "10.2026";
  const grossRows = [{
    "ID Number": "1", Business: "AHN", L07: "MKT LOCAL NORTH", "Tháng báo cáo": month,
    "TOTAL PAYMENT": 1720000, "Charge MKT Local": 1720000,
  }];
  const roster = [{ month, ID: "000000000001", "Charge to Center": "NTW", Amount: 2000000, Duration: "04:00", Type: "MOTH01" }];
  const pivot = buildPivotFromAppData(grossRows, [], roster, month);
  assert.deepEqual(Object.keys(pivot.groupedData.AHN), ["NTW"]);
  assert.deepEqual(pivot.typeColumns, ["LDEC01", "LDEM01", "LPAR01", "LRET01", "MOTH01"]);
  assert.equal(pivot.groupedData.AHN.NTW[month].MOTH01, 2000000);
  assert.equal(getPivotRowTotal(pivot.groupedData.AHN.NTW[month]), 2000000);
  assert.deepEqual(pivot.mktReconciliation[month], {
    grossPay: 1720000, roster: 2000000, pendingGrossPay: 0, mismatchedEmployees: 1,
  });
});

test("a changed or deleted Gross Pay period invalidates the corresponding Pivot cache only", () => {
  const group = (september: number, october: number) => ({ AHN: { "HN0027.OPK": {
    "09.2026": { LXO: september }, "10.2026": { LXO: october },
  } } });
  const baseline = group(100, 200);
  const cached = group(110, 220);
  const edited = group(100, 300);
  assert.deepEqual(reuseUnchangedPivotMonths(edited, getPivotSourceKeys(edited), cached, getPivotSourceKeys(baseline)), group(110, 300));
  assert.deepEqual(reuseUnchangedPivotMonths(edited, getPivotSourceKeys(edited), cached, getPivotSourceKeys(baseline), ["09.2026"]), edited);
  const afterDelete = omitPivotMonths(edited, ["10.2026"]);
  assert.deepEqual(reuseUnchangedPivotMonths(afterDelete, getPivotSourceKeys(afterDelete), cached, getPivotSourceKeys(baseline)),
    omitPivotMonths(cached, ["10.2026"]));
});
