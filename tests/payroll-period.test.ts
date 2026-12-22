import assert from "node:assert/strict";
import test from "node:test";
import {
  guessMasterRegion,
  inferArisingYear,
  inferNearestYear,
  parseMonthFromFileName,
  parseTypedPayrollMonth,
  shiftPayrollMonth,
} from "../src/app/lib/utils/payroll-period";
import { createImportNotes } from "../src/app/lib/utils/master-import-notes";
import { masterInputMonth } from "../src/app/lib/utils/master-process-selection";

test("a year written in the file name always wins", () => {
  for (const [name, expected] of [
    ["INTERN REPORT TN 12.2025.xlsx", "12.2025"],
    ["INTERN REPORT TH 12.2026.xlsx", "12.2026"],
    ["FINAL T12.2026.xlsx", "12.2026"],
    ["FINAL NORTH_12.2026.xlsx", "12.2026"],
    ["FINAL NORTH 122026.xlsx", "12.2026"],
    ["FINAL 2026-12.xlsx", "12.2026"],
    ["FINAL NORTH 12_2026 (1).xlsx", "12.2026"],
    ["FINAL THÁNG 1 2027.xlsx", "01.2027"],
    ["Bao cao 25.12.2026.xlsx", "12.2026"],
    ["FINAL T12-26.xlsx", "12.2026"],
  ]) {
    assert.equal(parseMonthFromFileName(name, "03.2026"), expected, name);
  }
});

test("a file name without a year takes the year closest to the selected month", () => {
  for (const [name, selected, expected] of [
    ["FINAL NORTH T12.xlsx", "12.2026", "12.2026"],
    ["FINAL NORTH T12.xlsx", "11.2026", "12.2026"],
    ["FINAL NORTH T12.xlsx", "01.2026", "12.2025"],
    ["FINAL NORTH T12.xlsx", "03.2026", "12.2025"],
    ["FINAL T11.xlsx", "11.2026", "11.2026"],
    ["FINAL T1.xlsx", "12.2026", "01.2027"],
    ["FINAL T5.xlsx", "04.2026", "05.2026"],
    ["INTERN REPORT TN 12.xlsx", "12.2026", "12.2026"],
    ["INTERN REPORT TH 12.xlsx", "01.2027", "12.2026"],
    ["FINAL THÁNG 12.xlsx", "12.2026", "12.2026"],
    ["FINAL NORTH 12 (2).xlsx", "12.2026", "12.2026"],
  ]) {
    assert.equal(parseMonthFromFileName(name, selected), expected, `${name} @ ${selected}`);
  }
});

test("a file name without a clear month is not guessed", () => {
  for (const name of ["HOLD PART2.xlsx", "FINAL NORTH.xlsx", "FINAL NORTH (2).xlsx", "ROSTER V2.xlsx", ""]) {
    assert.equal(parseMonthFromFileName(name, "12.2026"), null, name);
  }
});

test("a typed month accepts the usual spellings and rejects anything else", () => {
  for (const [typed, expected] of [
    ["12.2025", "12.2025"], ["1/2026", "01.2026"], ["2025-12", "12.2025"], ["122025", "12.2025"],
    ["202512", "12.2025"], ["T12/2025", "12.2025"], ["tháng 12 năm 2025", "12.2025"], ["12 2025", "12.2025"],
    ["12.25", "12.2025"], ["  03.2027 ", "03.2027"], ["12", "12.2026"], ["1", "01.2027"], ["t2", "02.2027"],
  ]) {
    assert.equal(parseTypedPayrollMonth(typed, "12.2026"), expected, typed);
  }
  for (const typed of ["", "13.2025", "0.2025", "12.1899", "abc", "12.2025x", "2025", "12.202"]) {
    assert.equal(parseTypedPayrollMonth(typed, "12.2026"), null, typed);
  }
});

test("year inference works in every year, not only 2025 and 2026", () => {
  assert.equal(inferArisingYear(12, 12, 2026), 2026);
  assert.equal(inferArisingYear(11, 12, 2026), 2026);
  assert.equal(inferArisingYear(12, 1, 2027), 2026);
  assert.equal(inferArisingYear(12, 3, 2028), 2027);
  assert.equal(inferArisingYear(2, 3, 2028), 2028);
  assert.equal(inferNearestYear(12, "01.2028"), 2027);
  assert.equal(inferNearestYear(1, "12.2028"), 2029);
});

test("the region code in a file name is not confused with THÁNG", () => {
  assert.equal(guessMasterRegion("INTERN REPORT THÁNG 12.2026 PT.xlsx"), "PHU THO");
  assert.equal(guessMasterRegion("INTERN REPORT TH 12.2026.xlsx"), "THANH HOA");
  assert.equal(guessMasterRegion("INTERN REPORT_TN_12.2026.xlsx"), "THAI NGUYEN");
  assert.equal(guessMasterRegion("FINAL NORTH THANG 12.xlsx"), "NORTH");
  assert.equal(guessMasterRegion("MKT LOCAL NORTH T12.xlsx"), "MKT LOCAL NORTH");
  assert.equal(guessMasterRegion("INTERN REPORT THÁNG 12.xlsx"), "");
});

test("a month moves across the year end in both directions", () => {
  assert.equal(shiftPayrollMonth("12.2026", 1), "01.2027");
  assert.equal(shiftPayrollMonth("01.2026", -1), "12.2025");
  assert.equal(shiftPayrollMonth("06.2026", 1), "07.2026");
  assert.equal(shiftPayrollMonth("abc", 1), "abc");
});

test("a Setting Master row shows the month it is processed into, in any year", () => {
  assert.equal(masterInputMonth({ name: "FINAL NORTH.xlsx", month: "12.2025" }, "03.2026"), "12.2025");
  assert.equal(masterInputMonth({ name: "FINAL NORTH.xlsx", month: "1.2027" }, "03.2026"), "01.2027");
  assert.equal(masterInputMonth({ name: "FINAL NORTH T12.xlsx", month: "" }, "12.2026"), "12.2026");
  assert.equal(masterInputMonth({ name: "FINAL NORTH.xlsx" }, "11.2026"), "11.2026");
});

test("the import reports people left out, not total lines", () => {
  const notes = createImportNotes();
  notes.add("missingId", { "Full name": "Tran Thi Binh", "TOTAL PAYMENT": "1.200.000" });
  notes.add("missingId", { "Full name": "TỔNG CỘNG", "TOTAL PAYMENT": 9000000 });
  notes.add("missingId", { "Full name": "", "TOTAL PAYMENT": 9000000 });
  notes.add("duplicateBank", { "Full name": "Le Van Cuong", "TOTAL PAYMENT": 50000 });
  notes.add("duplicateBank", { "Full name": "Cong Van Minh", "TOTAL PAYMENT": 0 });
  notes.add("missingAccount", { "Full name": "Tống Thị Hà", "TOTAL PAYMENT": 70000 });
  for (const name of ["Tổng", "TỔNG SỐ TIỀN", "Grand total", "Subtotal"]) notes.add("missingAccount", { "Full name": name, "TOTAL PAYMENT": 1 });
  assert.deepEqual(notes.messages(), [
    "1 dòng Sheet 1 thiếu ID Number, không đưa vào Gross Pay (1.200.000đ)",
    "1 dòng BANK thiếu số tài khoản, không đưa vào Bank (70.000đ)",
    "1 dòng BANK trùng giữa các sheet hoặc file, chỉ tính một lần (50.000đ)",
  ]);
});
