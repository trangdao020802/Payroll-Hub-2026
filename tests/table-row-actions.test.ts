import assert from "node:assert/strict";
import test from "node:test";
import { calculateTimesheet } from "../src/app/workers/timesheet.worker";
import { TASK_COLUMNS } from "../src/app/constants/timesheet-logic";
import { buildCenterTable } from "../src/app/lib/utils/center-table";
import { hasRequiredDeductionsFields, isDraftDeductionsRow, settleDraftDeductionsRow } from "../src/app/lib/utils/deductions-row-validation";
import { createDeductionsRowProjector, insertDeductionsDrafts, projectDeductionsDrafts } from "../src/app/lib/utils/deductions-view";
import { reconcileHoldTransactionRows } from "../src/app/lib/utils/hold-carryover";
import { downloadableBankRows } from "../src/app/lib/utils/excel-export";
import { removeSourceRows } from "../src/app/lib/utils/table-originals";
import { applyTransactionDraftCellEdit, createBlankTransactionRow, insertTransactionRow } from "../src/app/lib/utils/transaction-draft";
import {
  applyTimesheetRosterCellEdit,
  createTimesheetRosterRow,
  removeTimesheetRosterRows,
  timesheetCenterSourceRows,
  timesheetEmployeeSourceRows,
} from "../src/app/lib/utils/timesheet-edits";

type Row = Record<string, unknown>;
const reload = <T>(value: T): T => JSON.parse(JSON.stringify(value));

// ── Deductions ───────────────────────────────────────────────────────────────
const deduction = (name: string, id: string): Row => ({
  id: `ded-${id}`, "ID Number": id, "Full name": name, BU: "AHN", L07: "HN0017.HNI", "TOTAL PAYMENT": 100, "Tháng báo cáo": "02.2026", "Nghiệp vụ": "Add",
});
const newDeduction: Row = { id: "custom_1", _isNew: true, "ID Number": "", "Full name": "", BU: "", L07: "", "TOTAL PAYMENT": "", "Tháng báo cáo": "02.2026" };

test("a new Deductions row is shown under the clicked row until it is complete, and never counts before that", () => {
  const source = [deduction("AN", "001"), newDeduction, deduction("BINH", "002")];
  const saved = createDeductionsRowProjector("02.2026")(source);
  assert.deepEqual(saved.map(row => row["Full name"]), ["AN", "BINH"]);
  const drafts = projectDeductionsDrafts(source, "02.2026");
  assert.deepEqual(drafts.map(row => [row.id, row._originalIndex, row["Tháng báo cáo"]]), [["custom_1", 1, "02.2026"]]);
  // The table sorts its rows; the new row still follows the row it was added under.
  assert.deepEqual(insertDeductionsDrafts([saved[1], saved[0]], drafts).map(row => row.id), ["ded-002", "ded-001", "custom_1"]);
});

test("several new Deductions rows keep their order, and one whose neighbour is hidden goes on top", () => {
  const source = [deduction("AN", "001"), newDeduction, { ...newDeduction, id: "custom_2" }];
  const saved = createDeductionsRowProjector("02.2026")(source);
  const drafts = projectDeductionsDrafts(source, "02.2026");
  assert.deepEqual(insertDeductionsDrafts(saved, drafts).map(row => row.id), ["ded-001", "custom_1", "custom_2"]);
  assert.deepEqual(insertDeductionsDrafts([], drafts).map(row => row.id), ["custom_1", "custom_2"]);
});

test("a new Deductions row survives a reload, and an imported subtotal row still does not", () => {
  const rows = [deduction("AN", "001"), newDeduction, { "TOTAL PAYMENT": 900, BU: "AHN" }];
  const kept = reload(rows).filter((row: Row) => hasRequiredDeductionsFields(row) || isDraftDeductionsRow(row));
  assert.deepEqual(reconcileHoldTransactionRows(kept).map(row => row.id), ["ded-001", "custom_1"]);
});

test("a new Deductions row becomes a normal row once ID, name, BU and L07 are filled", () => {
  let row: Row = { ...newDeduction, "ID Number": "003", "Full name": "CUONG", BU: "AHN" };
  assert.equal(settleDraftDeductionsRow(row)._isNew, true);
  row = settleDraftDeductionsRow({ ...row, L07: "HN0017.HNI" });
  assert.equal("_isNew" in row, false);
  assert.equal(createDeductionsRowProjector("02.2026")([row]).length, 1);
});

// ── Gross Pay ────────────────────────────────────────────────────────────────
test("deleting several rows removes only those rows, not others with the same ID and amount", () => {
  const rows = [
    { id: "a", "ID Number": "001", "TOTAL PAYMENT": 100 },
    { id: "b", "ID Number": "001", "TOTAL PAYMENT": 100 },
    { "ID Number": "002", "TOTAL PAYMENT": 50 },
    { "ID Number": "002", "TOTAL PAYMENT": 50 },
  ];
  const shown: Row[] = rows.map((row, index) => ({ ...row, _originalIndex: index }));
  assert.deepEqual(removeSourceRows(rows, [shown[1], shown[2]]), [rows[0], rows[3]]);
  assert.equal(removeSourceRows(rows, []), rows);
});

// ── Bulk Payment ─────────────────────────────────────────────────────────────
const transfer = (index: number): Row => ({
  id: `tx-${index}`, "Payment Serial Number": index, "Beneficiary Name": `NAME ${index}`, "Beneficiary Account No.": `10${index}`, "Payment Amount": 1000 * index,
});

test("a new transaction goes under the clicked row and the serial numbers follow", () => {
  const added = createBlankTransactionRow("02.2026", "tx-new");
  assert.equal(added["Tháng báo cáo"], "02.2026");
  assert.equal(added["Transaction Currency"], "VND");
  assert.equal(added["Transaction Type Code"], "BT");
  const rows = insertTransactionRow([transfer(1), transfer(2)], transfer(1), added);
  assert.deepEqual(rows.map(row => [row["Payment Serial Number"], row.id]), [[1, "tx-1"], [2, "tx-new"], [3, "tx-2"]]);
  assert.deepEqual(insertTransactionRow([], undefined, added).map(row => row["Payment Serial Number"]), [1]);
});

test("a new transaction can be filled in, and stays out of the bank file while it is blank", () => {
  const rows = insertTransactionRow([transfer(1)], transfer(1), createBlankTransactionRow("02.2026", "tx-new"));
  assert.deepEqual(downloadableBankRows(rows).map(row => row.id), ["tx-1"]);
  const named = applyTransactionDraftCellEdit(rows, null, rows[1], "Beneficiary Account No.", "3346714831")!;
  assert.equal("_isNew" in named.rows[1], false);
  assert.deepEqual(downloadableBankRows(named.rows).map(row => row.id), ["tx-1", "tx-new"]);
});

// ── Timesheet ────────────────────────────────────────────────────────────────
const shift = (id: string, name: string, center: string, day: string, extra: Row = {}): Row => ({
  "ID Number": id, "Full name": name, Date: `${day}/12/2026`, Type: "Admin", From: "08:00", To: "10:00", center, _uuid: `${id}-${center}-${day}`, ...extra,
});
const calculate = (rosterData: Row[]) => {
  const result = calculateTimesheet({
    rosterData: reload(rosterData), salaryScaleData: [], staffData: [], cacheData: [], fromDateStr: "2026-12-01", toDateStr: "2026-12-31",
    preferredYear: 2026, appData: {}, checkTAsMap: {}, classSizeMap: {}, TASK_COLUMNS,
  });
  assert.equal(result.error, undefined);
  return result;
};
const roster = [
  shift("001099000001", "NGUYEN VAN AN", "HN0017.HNI", "05"),
  shift("001099000001", "NGUYEN VAN AN", "BN0001.LTT", "06"),
  shift("001099000002", "TRAN THI BINH", "BN0001.LTT", "06"),
];

test("a new Raw Data row keeps the person, day and center, and pays nothing until hours are typed", () => {
  const before = calculate(roster);
  const clicked = before.processedRosterData.find((row: Row) => row.l07 === "BN0001.LTT" && row.ma_nv === "001099000001");
  const added = createTimesheetRosterRow(clicked, "new-1");
  const withRow = calculate([...roster, added, createTimesheetRosterRow(clicked, "new-2")]);
  const shown = withRow.processedRosterData.filter((row: Row) => row._isNew);
  // Two blank rows for the same person and day are two rows, not a repeated import.
  assert.deepEqual(shown.map((row: Row) => row.id).sort(), ["new-1", "new-2"]);
  assert.deepEqual([shown[0].ma_nv, shown[0].full_name, shown[0].ngay, shown[0].l07, shown[0].type, shown[0].payment],
    ["001099000001", "NGUYEN VAN AN", "06/12/2026", "BN0001.LTT", "", 0]);
  const paid = (result: { employeeSummary: Row[] }) => result.employeeSummary.reduce((sum, row) => sum + Number(row.totalSalary), 0);
  assert.equal(paid(withRow), paid(before));

  let filled = applyTimesheetRosterCellEdit(added, "type", "Admin");
  filled = applyTimesheetRosterCellEdit(filled, "gio_vao", "13:00");
  assert.equal(filled._isNew, true);
  filled = applyTimesheetRosterCellEdit(filled, "gio_ra", "15:00");
  assert.equal("_isNew" in filled, false);
  assert.equal(paid(calculate([...roster, filled])), paid(before) + 40000);
});

test("deleting an employee or center row removes exactly the shifts behind it", () => {
  const { processedRosterData, employeeSummary, centerSummary } = calculate(roster);
  const anAtBn = employeeSummary.find((row: Row) => row.employeeId === "001099000001" && row.center === "BN0001.LTT");
  const left = removeTimesheetRosterRows(roster, timesheetEmployeeSourceRows(processedRosterData, anAtBn));
  assert.deepEqual(left.map(row => row._uuid), [roster[0]._uuid, roster[2]._uuid]);

  // The file writes the center as a name; the table shows its L07.
  const named = roster.map(row => ({ ...row, center: row.center === "BN0001.LTT" ? "Ly Thai To" : row.center }));
  const recalculated = calculate(named);
  const center = recalculated.centerSummary.find((row: Row) => row.l07 !== "HN0017.HNI");
  assert.ok(center && centerSummary.length === 2);
  assert.equal(removeTimesheetRosterRows(named, timesheetCenterSourceRows(recalculated.processedRosterData, center)).length, 1);
});

test("deleting a shift also removes its repeated imports, so the row does not come back", () => {
  const twice = [...roster, { ...roster[0], _uuid: "second-import" }];
  const { processedRosterData } = calculate(twice);
  const shown = processedRosterData.find((row: Row) => row.l07 === "HN0017.HNI");
  const left = removeTimesheetRosterRows(twice, [shown]);
  assert.equal(calculate(left).processedRosterData.filter((row: Row) => row.l07 === "HN0017.HNI").length, 0);
});

test("clearing Type in Raw Data leaves the class where it is", () => {
  const taught = shift("001099000001", "NGUYEN VAN AN", "HN0017.HNI", "05", { Type: "In-class", Class: "HNI-PRI1-0001" });
  const typeAndClass = (row: Row) => { const [shown] = calculate([row]).processedRosterData; return [shown.type, shown.class]; };
  assert.deepEqual(typeAndClass(taught), ["In-class", "HNI-PRI1-0001"]);
  assert.deepEqual(typeAndClass(applyTimesheetRosterCellEdit(taught, "type", "")), ["", "HNI-PRI1-0001"]);
  // An imported file that only wrote the type under Class is still corrected.
  assert.deepEqual(typeAndClass({ ...taught, Type: "", Class: "Admin" }), ["Admin", ""]);
  // A new row can have its class typed before its type.
  const [clicked] = calculate([taught]).processedRosterData;
  const withClass = applyTimesheetRosterCellEdit(createTimesheetRosterRow(clicked, "new-1"), "class", "HNI-PRI1-0002");
  const added = calculate([taught, withClass]).processedRosterData.find((row: Row) => row.id === "new-1");
  assert.deepEqual([added.type, added.class], ["", "HNI-PRI1-0002"]);
});

test("Roster Center columns that are always recalculated cannot be typed over", () => {
  const { centerColumns } = buildCenterTable([{ l07: "HN0017.HNI", chargeLxo: 1000 }], [{ taskType: "LDEM01", chargeToCenterMkt: "HN0017.HNI", workingHours: 1 }]);
  assert.deepEqual(centerColumns.filter(column => "readOnly" in column && column.readOnly).map(column => column.key), ["mktLocalNorth::LDEM01", "totalSalary"]);
});
