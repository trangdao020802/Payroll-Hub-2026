import { parseMoneyToNumber } from "./data-utils";
import { parsePayrollMonth } from "./hold-carryover";
import { payrollRowMonth } from "./payroll-month-rows";

export function normalizeGrossPayBusiness(value: unknown): string {
  const business = String(value || "").trim().toUpperCase();
  if (business === "AHN_HP") return "AHP";
  return business === "UNKNOWN" || !business ? "OTHER" : business;
}

export function grossPayRowAmount(row: Record<string, unknown>): number | undefined {
  const rawAmount = [row["TOTAL PAYMENT"], row["Payment Amount"], row["Grand Total"],
    row["GRAND TOTAL"], row["Total Payment"], row["Số tiền"], row["Sale Incentive Amount"],
    row["TOTAL"], row["THỰC NHẬN"]].find(value => value != null && String(value).trim() !== "");
  return rawAmount === undefined ? undefined : parseMoneyToNumber(rawAmount);
}

export function grossPayRowVisible(row: Record<string, unknown>): boolean {
  return !!row && !row._isSubtotal && !row._isTotalRow &&
    (row._isNew === true || !!String(row["ID Number"] || row.id_number || row["Mã AE"] || row["Mã ae"] || "").trim());
}

export function grossPayTableMonth(row: Record<string, unknown>, reportingMonth: string): string {
  if (!row) return reportingMonth;
  const month = row["Tháng báo cáo"] || row._fileMonth || row["Tháng"] || row.Month || row.month || row["Report Month"];
  const label = String(month || "").trim();
  if (!label) return reportingMonth;
  const short = label.match(/^(?:THÁNG|THANG|T)?\s*(0?[1-9]|1[0-2])$/i);
  if (short) return `${short[1].padStart(2, "0")}.${reportingMonth.slice(-4)}`;
  return parsePayrollMonth(label.replace(/(\d)\s+((?:19|20)\d{2})$/, "$1.$2"))?.dot || label;
}

/** Report totals come from employee rows in Gross Pay, before deductions. */
export function grossPayTotalsByMonth(rows: readonly Record<string, unknown>[], reportMonth?: string) {
  const selected = reportMonth === undefined ? undefined : parsePayrollMonth(reportMonth)?.dot;
  const totals = new Map<string, Map<string, number>>();
  if (reportMonth !== undefined && !selected) return totals;
  for (const row of rows) {
    if (!row || row._isSubtotal || row._isTotalRow ||
        !String(row["ID Number"] || row.id_number || row["Mã AE"] || row["Mã ae"] || "").trim()) continue;
    const month = payrollRowMonth(row);
    if (!month || (selected && month !== selected)) continue;
    const business = normalizeGrossPayBusiness(row.Business || row.BU);
    const amount = grossPayRowAmount(row) ?? 0;
    const monthTotals = totals.get(month) || new Map<string, number>();
    monthTotals.set(business, (monthTotals.get(business) || 0) + amount);
    totals.set(month, monthTotals);
  }
  return totals;
}

export const GROSS_PAY_CHARGE_COLUMNS = [
  "CHARGE TO LXO",
  "CHARGE TO EC",
  "CHARGE TO PT-DEMO",
  "Charge MKT Local",
  "CHARGE TO OTHER",
  "Charge Renewal Projects",
  "Charge Discovery Camp",
  "Charge Summer Outing",
  "Charge Summer Instructors",
  "Extra Summer Instructors",
] as const;

/**
 * Keep the Gross Pay total supplied by Sheet 1 as the source of truth. Some
 * workbooks contain additional charge columns that are not part of the
 * standard display schema, so rebuilding the total from a fixed list can
 * silently discard valid payroll amounts.
 */
export function resolveGrossPayTotal(row: Record<string, unknown>): number {
  const sourceTotal = parseMoneyToNumber(row["TOTAL PAYMENT"]);
  if (sourceTotal !== 0) return sourceTotal;

  return GROSS_PAY_CHARGE_COLUMNS.reduce(
    (sum, column) => sum + parseMoneyToNumber(row[column]),
    0,
  );
}

/**
 * Replace only the Extra Summer Instructors portion of a Gross Pay row.
 * Reapplying the same bonus is idempotent and never rebuilds TOTAL PAYMENT
 * from a partial list of charge columns.
 */
export function applyExtraSummerInstructorBonus(
  row: Record<string, unknown>,
  bonusAmount: unknown,
): Record<string, unknown> {
  const nextBonus = Math.abs(parseMoneyToNumber(bonusAmount));
  const previousBonus =
    Math.abs(parseMoneyToNumber(row["Extra Summer Instructors"])) ||
    Math.abs(
      parseMoneyToNumber(row["CHARGE TO EXTRA SUMMER INSTRUCTORS"]),
    );
  const currentTotal = resolveGrossPayTotal(row);

  return {
    ...row,
    "Extra Summer Instructors": nextBonus,
    "CHARGE TO EXTRA SUMMER INSTRUCTORS": nextBonus,
    "TOTAL PAYMENT": currentTotal - previousBonus + nextBonus,
  };
}
