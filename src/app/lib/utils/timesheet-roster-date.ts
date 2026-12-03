import { parseAnyDate, toVietnamDateString } from "./data-utils";
import { spreadsheetDayKey } from "./roster-spreadsheet";
export { ROSTER_DATE_FIELDS } from "./roster-spreadsheet";

/** Calendar day in a Roster cell, independent of the selected payroll period. */
export function getTimesheetRosterDateKey(value: unknown): string {
  let source = value;
  if (typeof value === "string") {
    const raw = value.trim().replace(/^(?:Mon|Tue|Wed|Thu|Fri|Sat|Sun)[a-z]*\s+(?=\d)/i, "");
    const ymd = raw.match(/^(\d{4})[./-](\d{1,2})[./-](\d{1,2})$/);
    const shortDate = raw.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{2}|\d{4})(?:[,\s]+\d{1,2}:\d{2}(?::\d{2})?(?:\s*[AP]M)?)?$/i);
    if (ymd) {
      source = [ymd[3], ymd[2], ymd[1]].join("/");
    } else if (shortDate) {
      const [, first, second, year] = shortDate;
      // Keep day/month for ambiguous text. In 1/29/2026 only month/day is possible.
      source = (Number(second) > 12 ? [second, first, year] : [first, second, year]).join("/");
    } else if (/^\d{5}(?:\.\d+)?$/.test(raw)) {
      source = Number(raw);
    } else if (/^[\d\s./-]*$/.test(raw)) {
      // A day, month or year alone is not a shift date.
      return "";
    }
  }
  if (typeof source === "number") return spreadsheetDayKey(source);
  const date = parseAnyDate(source);
  return date ? toVietnamDateString(date) : "";
}
