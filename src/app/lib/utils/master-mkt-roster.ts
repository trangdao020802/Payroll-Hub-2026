import { parseDurationToHours } from "../schemas/excel-schema";
import { getL07FromFileName, resolveMktRosterCenter } from "./center-utils";
import { formatIdNumber, parseMoneyToNumber } from "./data-utils";
import { normalizeMasterSheetName } from "./master-sheet-utils";

export function isMktLocalPool(value: unknown): boolean {
  const name = normalizeMasterSheetName(value).replace(/[_-]+/g, " ");
  return /^(?:MKT(?: LOCAL)?$|MKT LOCAL NORTH\b|MKT (?:HN|HP|TH|TN|PT|BN|HY|NA|VINH?|VP|QN)\b)/.test(name);
}

export function mktEmployeeId(row: Record<string, unknown>): string {
  return formatIdNumber(row.employeeId || row.ma_nv || row["ID Number"] || row.id_number || row.ID || row["Mã NV"]).toUpperCase();
}

export function mktRosterAmount(row: Record<string, unknown>): number {
  const amount = [row.amount, row.Amount, row.AMOUNT, row["TOTAL PAYMENT"], row.totalPayment, row.TOTAL, row.calculatedSalary]
    .find(value => value != null && String(value).trim() !== "");
  if (amount !== undefined) return parseMoneyToNumber(amount);
  const hours = row.durationHours != null
    ? parseMoneyToNumber(row.durationHours)
    : parseDurationToHours(row.duration ?? row.Duration ?? row.DURATION ?? row.HOURS);
  return hours * 20000;
}

const columns = {
  id: ["ID NUMBER", "ID", "MA NV", "MANV", "TEACHER ID", "EMP ID"],
  name: ["FULL NAME", "NAME", "HO VA TEN", "HO TEN", "TEN"],
  center: ["L07", "CENTER", "CENTERS", "TRUNG TAM", "MA AE", "AE CODE", "AE", "LOCATION", "CO SO", "MA TT"],
  charge: ["CHARGE TO CENTER MKT", "CHARGE TO CENTER", "CHARGETOCENTER", "CHARGETOCENTERCODE"],
  type: ["TYPE", "TASK TYPE", "TYPE CODE", "TASKTYPE", "CODE", "LOAI", "ACTIVITY"],
  date: ["DATE", "NGAY", "TK_DATE", "SESSION DATE", "DAY"],
  className: ["CLASS", "LOP", "CLASS CODE", "MA LOP"],
  from: ["FROM", "START", "START TIME", "TU"],
  to: ["TO", "END", "END TIME", "DEN"],
  duration: ["DURATION", "HOURS", "HOUR", "SO GIO", "GIO", "TK_DURATION", "TOTAL HOURS"],
  amount: ["AMOUNT", "TOTAL PAYMENT", "TOTAL AMOUNT", "SO TIEN", "LUONG", "THUC NHAN", "TOTAL"],
  notes: ["NOTES", "NOTE", "GHI CHU", "REMARKS"],
};

// Compared without case, diacritics, spaces or punctuation ("Tách tỉnh", "TACH_TINH").
const provinceColumns = ["TACHTINH", "TINH", "TINHTHANH", "PROVINCE"];
const compactHeader = (value: unknown) => normalizeMasterSheetName(value).replace(/[^A-Z0-9]/g, "");

/** Read the MKT workbook's selected Roster sheet for Master and Pivot uploads. */
export function readMasterMktRosterSheet(
  rows: unknown[][],
  month: string,
  sourceFile: string,
): Record<string, unknown>[] | null {
  type Column = keyof typeof columns;
  const columnNames = Object.keys(columns) as Column[];
  let headerRow = -1;
  let indices = {} as Record<Column, number>;
  for (let row = 0; row < Math.min(30, rows.length); row++) {
    const headers = rows[row].map(normalizeMasterSheetName);
    const candidate = Object.fromEntries(columnNames.map(name => [name,
      columns[name].map(label => headers.indexOf(label)).find(index => index >= 0) ?? -1,
    ])) as Record<Column, number>;
    if (Math.max(candidate.charge, candidate.center, candidate.className) < 0 ||
        Math.max(candidate.amount, candidate.duration) < 0) continue;
    headerRow = row;
    indices = candidate;
    break;
  }
  if (headerRow < 0) return null;
  const compactHeaders = rows[headerRow].map(compactHeader);
  const provinceIndex = provinceColumns.map(label => compactHeaders.indexOf(label)).find(index => index >= 0) ?? -1;

  const output: Record<string, unknown>[] = [];
  for (const row of rows.slice(headerRow + 1)) {
    const value = (column: Column) => row[indices[column]];
    const label = (column: Column) => String(value(column) ?? "").trim();
    const employeeId = formatIdNumber(value("id"));
    if (indices.id >= 0 && !employeeId) continue;
    const center = label("center") || getL07FromFileName(sourceFile);
    const className = label("className");
    const chargeToCenterMkt = label("charge") || (isMktLocalPool(center) ? className : "");
    const target = resolveMktRosterCenter(chargeToCenterMkt || center);
    if (!target.l07 || isMktLocalPool(target.l07)) continue;

    const fullName = label("name");
    const date = label("date");
    const type = label("type");
    const from = label("from");
    const to = label("to");
    const duration = parseDurationToHours(value("duration"));
    const tachTinh = provinceIndex >= 0 ? String(row[provinceIndex] ?? "").trim() : "";
    output.push({
      _sourceFile: sourceFile, _fileMonth: month, month,
      center, maAE: center, l07: target.l07, business: target.business, isMktLocal: true,
      chargeToCenterMkt, chargeToCenterCode: chargeToCenterMkt,
      employeeId, ma_nv: employeeId, fullName, full_name: fullName,
      date, ngay: date, type, taskType: type, class: className, classCode: className,
      from, gio_vao: from, to, gio_ra: to, duration, durationHours: duration, notes: label("notes"),
      ...(label("amount") ? { amount: parseMoneyToNumber(value("amount")) } : {}),
      ...(tachTinh ? { tachTinh } : {}),
    });
  }
  return output;
}
