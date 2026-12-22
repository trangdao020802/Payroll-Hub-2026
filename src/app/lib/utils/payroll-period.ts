import { parsePayrollMonth, type PayrollMonth } from "./hold-carryover";

/** Turns "Tháng 12", "THÁNG 12", "thang 12" into one comparable form. */
function normalizeMonthText(value: string): string {
  return value
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/[Đđ]/g, "D")
    .toUpperCase();
}

function dotMonth(month: number, year: number): string {
  return `${String(month).padStart(2, "0")}.${year}`;
}

function currentCalendarMonth(): PayrollMonth {
  const now = new Date();
  return parsePayrollMonth(dotMonth(now.getMonth() + 1, now.getFullYear()))!;
}

/**
 * Year of a month written without one on a payroll record. A HOLD, ADD or
 * payment never comes from the future, so a month after the reporting month
 * belongs to the previous year. December 2026 read in December 2026 stays 2026.
 */
export function inferArisingYear(month: number, reportMonth: number, reportYear: number): number {
  return month > reportMonth ? reportYear - 1 : reportYear;
}

/**
 * Year of a month typed or found in a file name without one: the closest to
 * the selected month. In 01.2026 "T12" is 12.2025; in 11.2026 it is 12.2026.
 */
export function inferNearestYear(month: number, reference?: string): number {
  const base = parsePayrollMonth(reference) ?? currentCalendarMonth();
  const distance = month - base.month;
  if (distance >= 6) return base.year - 1;
  if (distance < -6) return base.year + 1;
  return base.year;
}

/** Moves a MM.YYYY month forward or back; other text is returned unchanged. */
export function shiftPayrollMonth(value: string, months: number): string {
  const month = parsePayrollMonth(value);
  if (!month) return value;
  const index = month.year * 12 + month.month - 1 + months;
  return dotMonth((index % 12) + 1, Math.floor(index / 12));
}

const MONTH = "(0?[1-9]|1[0-2])";
const TWO_DIGIT_MONTH = "(0[1-9]|1[0-2])";
const YEAR = "((?:19|20)\\d{2})";

/** A month that carries its own year, in any of the usual spellings. */
function readFullMonth(text: string): string | null {
  const monthFirst =
    text.match(new RegExp(`(?<!\\d)${MONTH}\\s*[./-]\\s*${YEAR}(?!\\d)`)) ||
    text.match(new RegExp(`(?<!\\d)${TWO_DIGIT_MONTH}[\\s_]*${YEAR}(?!\\d)`)) ||
    text.match(new RegExp(`(?<![A-Z0-9])(?:THANG|THG|TH|T|MONTH)[\\s._-]*${MONTH}[\\s_]+(?:NAM\\s*)?${YEAR}(?!\\d)`));
  if (monthFirst) return dotMonth(Number(monthFirst[1]), Number(monthFirst[2]));

  const yearFirst =
    text.match(new RegExp(`(?<!\\d)${YEAR}\\s*[./-]\\s*${MONTH}(?!\\d)`)) ||
    text.match(new RegExp(`(?<!\\d)${YEAR}[\\s_]*${TWO_DIGIT_MONTH}(?!\\d)`));
  return yearFirst ? dotMonth(Number(yearFirst[2]), Number(yearFirst[1])) : null;
}

/**
 * Reads a month typed by hand: 12.2025, 1/2026, 2025-12, 122025, T12/2025,
 * "tháng 12 2025", 12.25, or just 12 (closest to the selected month).
 * Returns MM.YYYY, or null when the text is not a month.
 */
export function parseTypedPayrollMonth(value: unknown, reference?: string): string | null {
  const text = normalizeMonthText(String(value ?? "")).trim();
  if (!text) return null;
  const body = text.replace(/^(?:THANG|THG|TH|T|MONTH)[\s._-]*/, "").replace(/\bNAM\b/, " ").trim();

  const monthFirst =
    body.match(new RegExp(`^${MONTH}\\s*[./\\-_\\s]\\s*(\\d{4}|\\d{2})$`)) ||
    body.match(new RegExp(`^${TWO_DIGIT_MONTH}(\\d{4})$`));
  if (monthFirst) {
    const year = Number(monthFirst[2]);
    return validMonth(Number(monthFirst[1]), monthFirst[2].length === 2 ? 2000 + year : year);
  }
  const yearFirst =
    body.match(new RegExp(`^(\\d{4})\\s*[./\\-_\\s]\\s*${MONTH}$`)) ||
    body.match(new RegExp(`^(\\d{4})${TWO_DIGIT_MONTH}$`));
  if (yearFirst) return validMonth(Number(yearFirst[2]), Number(yearFirst[1]));

  const monthOnly = body.match(new RegExp(`^${MONTH}$`));
  if (!monthOnly) return null;
  const month = Number(monthOnly[1]);
  return dotMonth(month, inferNearestYear(month, reference));
}

function validMonth(month: number, year: number): string | null {
  return year >= 2000 && year <= 2099 ? dotMonth(month, year) : null;
}

/** Words that come right before the month in Master file names. */
const FILE_LABELS = "THANG|THG|TH|T|MONTH|REPORT|FINAL|NORTH|TN|PT|HP|HN|THANH HOA|PHU THO|THAI NGUYEN|MKT|LOCAL";

/**
 * Month of a Master file from its name. A year in the name always wins;
 * without one the year closest to the selected month is used. Returns null
 * rather than guessing when the name has no clear month.
 */
export function parseMonthFromFileName(fileName: string, globalMonth?: string): string | null {
  if (!fileName) return null;
  const base = normalizeMonthText(fileName)
    .replace(/\.(?:XLSX|XLSM|XLS|CSV|GSHEET)\b/g, "")
    .replace(/\(\d+\)/g, " ");

  const full = readFullMonth(base);
  if (full) return full;

  const shortYear = base.match(
    new RegExp(`(?<![A-Z0-9])(?:THANG|THG|TH|T|MONTH)[\\s_-]*${MONTH}\\s*[./-]\\s*(\\d{2})(?!\\d)`),
  );
  if (shortYear) return dotMonth(Number(shortYear[1]), 2000 + Number(shortYear[2]));

  const labelled = base.match(
    new RegExp(`(?<![A-Z0-9])(?:${FILE_LABELS})[\\s._-]*${MONTH}(?![A-Z0-9])(?!\\s*[./-]\\s*\\d)`),
  );
  if (!labelled) return null;
  const month = Number(labelled[1]);
  return dotMonth(month, inferNearestYear(month, globalMonth));
}

/**
 * Bank region of a Master file from its name. Region codes must stand alone,
 * so "THÁNG 12" is never read as TH (Thanh Hóa).
 */
export function guessMasterRegion(fileName: string): string {
  const name = normalizeMonthText(fileName || "");
  const has = (codes: string) => new RegExp(`(?<![A-Z0-9])(?:${codes})(?![A-Z])`).test(name);
  if (name.includes("MKT") || name.includes("MARKETING")) return "MKT LOCAL NORTH";
  if (name.includes("NORTH")) return "NORTH";
  if (has("TN|THAI NGUYEN")) return "THAI NGUYEN";
  if (has("TH|THANH HOA")) return "THANH HOA";
  if (has("PT|PHU THO")) return "PHU THO";
  return "";
}
