import { parseAnyDate, toVietnamDateString } from "./data-utils";

export const ROSTER_DATE_FIELDS = [
  "date", "ngay", "ngày", "tk_date", "session date", "sessiondate",
  "ngày học", "date of class", "scheduledate", "ngày làm việc",
  "thời gian", "kỳ", "ngày trực", "ngày tháng",
];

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
  const date = parseAnyDate(source);
  if (!date) return "";
  // Spreadsheet serials count calendar days from a UTC epoch.
  return typeof source === "number" ? date.toISOString().slice(0, 10) : toVietnamDateString(date);
}
