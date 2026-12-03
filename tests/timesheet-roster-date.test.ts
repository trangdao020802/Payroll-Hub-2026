import assert from "node:assert/strict";
import test from "node:test";
import * as XLSX from "xlsx";
import { TASK_COLUMNS } from "../src/app/constants/timesheet-logic";
import { parseExcelData, prepareExcelResult } from "../src/app/workers/excelParser.worker";
import { calculateTimesheet } from "../src/app/workers/timesheet.worker";
import { getTimesheetRosterDateKey } from "../src/app/lib/utils/timesheet-roster-date";

function shift(Date: unknown, Type: string, From: string, To: string) {
  return { Center: "Van Quan", ID: "TEST-01", "Full Name": "Test Person", Date, Type, From, To };
}

function calculate(rows: ReturnType<typeof shift>[], fromDateStr = "", toDateStr = "") {
  const { rows: rosterData } = prepareExcelResult(rows, "HN-VQ-TA Roster.csv", "source", "roster");
  return calculateTimesheet({
    rosterData, fromDateStr, toDateStr, preferredYear: 2026, TASK_COLUMNS,
    appData: { Timesheet_InputList: [{ id: "source", l07: "HN0007.VQN" }] },
    classSizeMap: {}, checkTAsMap: {},
  });
}

test("identical displayed dates from different calendars keep separate days, IDs and times", () => {
  for (const date1904 of [false, true]) {
    const offset = date1904 ? 1462 : 0;
    const sheet = XLSX.utils.aoa_to_sheet([
      [null, "January and February"],
      [],
      [null, "Center", "ID", "Full Name", "Date", "Type", "From", "To", "Notes"],
      [null, "Van Quan", 123, "Test", 46024.75 - offset, "Support EC", 16.5 / 24, 21.5 / 24, "1/2/2026"],
      [null, "Van Quan", 123, "Test", 46054 - offset, "In-class ATLS", "17:40", "17:55"],
      [null, "Van Quan", 123, "Test", "1/2/2026", "Support EC", "17:45", "18:00"],
    ]);
    for (const key of ["C4", "C5", "C6"]) sheet[key].z = "000000";
    sheet.E4.z = "m/d/yyyy";
    sheet.E5.z = "d/m/yyyy";
    sheet.G4.z = sheet.H4.z = "hh:mm";
    const workbook = XLSX.utils.book_new();
    workbook.Workbook = { WBProps: { date1904 } };
    XLSX.utils.book_append_sheet(workbook, sheet, "Q_Roster");
    const bytes = XLSX.write(workbook, { type: "array", bookType: "xlsx" });
    const rows = parseExcelData(bytes, "VQN.xlsx", "roster");
    assert.deepEqual(rows.map(row => row.Date), ["2026-01-02", "2026-02-01", "1/2/2026"]);
    assert.deepEqual(rows.map(row => row.ID), ["000123", "000123", "000123"]);
    assert.deepEqual([rows[0].From, rows[0].To, rows[0].Notes], ["16:30", "21:30", "1/2/2026"]);
    const shifts = rows as ReturnType<typeof shift>[];
    assert.deepEqual(calculate(shifts, "2026-01-02", "2026-01-02").processedRosterData.map(
      row => row.overlap_check), ["Không trùng"]);
    const feb = calculate(shifts, "2026-02-01", "2026-02-01").processedRosterData;
    assert.equal(feb.length, 2);
    assert.ok(feb.every(row => row.overlap_total === 2));
    assert.equal(getTimesheetRosterDateKey(rows[2].Date), "2026-02-01");
  }
});

test("the VQN January Support EC shift never overlaps the four October 21 shifts", () => {
  const october = "Wed 2026-10-21";
  const rows = [
    shift("1/29/2026", "Support EC", "16:30", "21:30"),
    shift(october, "Pick up/ Drop off ATLS", "17:40", "17:55"),
    shift(october, "Pick up/ Drop off ATLS", "19:25", "19:35"),
    shift(october, "In-class ATLS", "19:35", "21:05"),
    shift(october, "Pick up/ Drop off ATLS", "21:05", "21:20"),
  ];
  const period = calculate(rows, "2026-10-21", "2026-11-20");
  assert.deepEqual(period.processedRosterData.map(row => [row.gio_vao, row.ngay, row.overlap_check]), [
    ["17:40", "21/10/2026", "Không trùng"], ["19:25", "21/10/2026", "Không trùng"],
    ["19:35", "21/10/2026", "Không trùng"], ["21:05", "21/10/2026", "Không trùng"],
  ]);
  assert.equal(period.employeeSummary[0].supportEc, 0);
  assert.equal(period.centerSummary[0].chargeEc, 0);

  const january = calculate(rows, "2026-01-21", "2026-02-20");
  assert.deepEqual(january.processedRosterData.map(row => [row.ngay, row.duration]), [["29/01/2026", 5]]);
  assert.equal(january.employeeSummary[0].supportEc, 5);
});

test("shifts without a calendar date cannot acquire the selected start date or enter payroll", () => {
  const rows = ["", "not a date", "31/02/2026", "2026-02-30", "10/2026"].map(
    date => shift(date, "Support EC", "16:30", "21:30"),
  );
  for (const [from, to] of [["2026-10-21", "2026-11-20"], ["", ""]]) {
    const result = calculate(rows, from, to);
    assert.equal(result.error, undefined);
    assert.deepEqual(result.processedRosterData, []);
    assert.deepEqual(result.employeeSummary, []);
    assert.deepEqual(result.centerSummary, []);
  }
});

test("equivalent dates identify one shift and genuine overlaps on that day are still flagged", () => {
  const rows = ["1/29/2026", "29/01/2026", "Thu 2026-1-29", 46051].map(
    date => shift(date, "Support EC", "16:30", "21:30"),
  );
  rows.push(shift("1/29/2026 12:00:00", "In-class ATLS", "19:35", "21:05"));
  rows.push(shift("01/02/2026", "Support EC", "16:30", "21:30"));
  const january = calculate(rows, "2026-01-29", "2026-01-29");
  assert.equal(january.processedRosterData.length, 2);
  assert.ok(january.processedRosterData.every(row => row.overlap_total === 2 && row.overlap_with_ids.length === 1));
  const february = calculate(rows, "2026-02-01", "2026-02-01");
  assert.deepEqual(february.processedRosterData.map(row => row.overlap_check), ["Không trùng"]);
});
