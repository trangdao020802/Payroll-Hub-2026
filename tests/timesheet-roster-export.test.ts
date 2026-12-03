import assert from "node:assert/strict";
import test from "node:test";
import { rosterGridValues } from "../api/gs-export";

test("Google grid export takes the original day only for typed Roster dates", () => {
  const value = (formattedValue: string) => ({ formattedValue });
  const date = (numberValue: number, type: string) => ({
    formattedValue: "1/2/2026", effectiveValue: { numberValue },
    effectiveFormat: { numberFormat: { type } },
  });
  const rows = rosterGridValues([
    { values: [value("Roster")] }, {},
    { values: ["ID", " Ngày làm việc ", "From", "Notes"].map(value) },
    { values: [value("000123"), date(46024, "DATE"), value("16:30"), date(46024, "DATE")] },
    { values: [value("000123"), date(46054.99, "DATE_TIME"), value("16:30")] },
    { values: [value("000123"), value("1/2/2026"), value("17:00")] },
    { values: [value("000123"), {}, value("17:00")] },
  ]);
  assert.deepEqual(rows.slice(3), [
    ["000123", "2026-01-02", "16:30", "1/2/2026"],
    ["000123", "2026-02-01", "16:30"],
    ["000123", "1/2/2026", "17:00"],
    ["000123", "", "17:00"],
  ]);
});
