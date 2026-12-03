export const ROSTER_DATE_FIELDS = [
  "date", "ngay", "ngày", "tk_date", "session date", "sessiondate",
  "ngày học", "date of class", "scheduledate", "ngày làm việc",
  "thời gian", "kỳ", "ngày trực", "ngày tháng",
];

const headerKey = (value: unknown) => String(value ?? "").trim().toLowerCase().replace(/[\s_]+/g, "");
const dateHeaders = new Set(ROSTER_DATE_FIELDS.map(headerKey));
export const isRosterDateHeader = (value: unknown) => dateHeaders.has(headerKey(value));

export function spreadsheetDayKey(serial: number, date1904 = false): string {
  const day = Math.floor(serial) + (date1904 ? 1462 : 0);
  if (!Number.isFinite(day) || day < 60 || day >= 100000) return "";
  return new Date(Date.UTC(1899, 11, 30) + day * 86400000).toISOString().slice(0, 10);
}

/** XLSX preserves the underlying calendar day on public and published Sheets. */
export function googleRosterWorkbookUrl(source: string): string {
  const gid = source.match(/[#&?]gid=(\d+)/)?.[1];
  const selection = gid ? `&gid=${gid}&single=true` : "";
  const published = source.match(/\/d\/e\/([\w-]{20,})/);
  if (published) return `https://docs.google.com/spreadsheets/d/e/${published[1]}/pub?output=xlsx${selection}`;
  const id = source.match(/(?:\/d\/|[?&]id=)([\w-]{15,})/)?.[1] || source.match(/^[\w-]{15,}$/)?.[0];
  return id ? `https://docs.google.com/spreadsheets/d/${id}/export?format=xlsx${selection}` : "";
}
