/* eslint-disable @typescript-eslint/no-explicit-any */
import type { AppData } from "../../types";
import { parseMoneyToNumber } from "./data-utils";
import { TRANSACTION_AMOUNT_COLUMN } from "./province";
import { normalizePeriod } from "./transaction-history";

type Row = Record<string, any>;

/** Display-only column of the all-months Batch Payment view. */
export const TRANSACTION_MONTH_COLUMN = "Tháng thanh toán";

export interface PaidTransactionMonth {
  /** YYYY-MM, as TransactionMonthCache keys it. */
  period: string;
  /** MM.YYYY, as the month picker shows it. */
  label: string;
  rows: Row[];
  total: number;
}

const safePeriod = (value: unknown): string => {
  try {
    return normalizePeriod(value);
  } catch {
    return "";
  }
};

export const transactionPeriodLabel = (period: string): string => {
  const [year, month] = period.split("-");
  return year && month ? `${month}.${year}` : period;
};

const paymentRows = (rows: readonly Row[] | undefined): Row[] =>
  (rows || []).filter((row) => row && !row._isTotalRow && !row._isSubtotal);

/**
 * Every month with a Batch Payment, newest first. The selected month uses the
 * rows on screen, so unsaved edits show; any other month uses its working copy
 * on this device, or else the version saved to the Payroll store.
 */
export function paidTransactionMonths(
  cache: AppData["TransactionMonthCache"],
  activePeriod: string,
  activeRows: readonly Row[],
): PaidTransactionMonth[] {
  const active = safePeriod(activePeriod);
  const periods = new Set<string>();
  for (const key of [...Object.keys(cache?.months || {}), ...Object.keys(cache?.cloudMonths || {}), active]) {
    const period = safePeriod(key);
    if (period) periods.add(period);
  }

  const rowsOf = (period: string): Row[] => {
    if (period === active) return paymentRows(activeRows);
    const working = cache?.months?.[period];
    if (working) return paymentRows(working.table?.data);
    return paymentRows(cache?.cloudMonths?.[period]?.rows as Row[] | undefined);
  };

  return [...periods]
    .sort((a, b) => b.localeCompare(a))
    .map((period) => {
      const rows = rowsOf(period);
      const total = rows.reduce((sum, row) => {
        const amount = parseMoneyToNumber(row[TRANSACTION_AMOUNT_COLUMN]);
        return Number.isFinite(amount) ? sum + amount : sum;
      }, 0);
      return { period, label: transactionPeriodLabel(period), rows, total };
    })
    .filter((month) => month.rows.length > 0);
}

/** Rows of one month for the all-months table: ids unique across months, month in its own column. */
export function withTransactionMonth(rows: readonly Row[], month: Pick<PaidTransactionMonth, "period" | "label">): Row[] {
  return rows.map((row, index) => ({
    ...row,
    id: `${month.period}#${index}`,
    [TRANSACTION_MONTH_COLUMN]: month.label,
  }));
}
