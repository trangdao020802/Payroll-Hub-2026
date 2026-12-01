import assert from "node:assert/strict";
import test from "node:test";
import { TASK_COLUMNS } from "../src/app/constants/timesheet-logic";
import { prepareExcelResult } from "../src/app/workers/excelParser.worker";
import { calculateTimesheet } from "../src/app/workers/timesheet.worker";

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
