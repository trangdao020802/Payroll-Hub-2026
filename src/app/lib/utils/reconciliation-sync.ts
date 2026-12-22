/* eslint-disable @typescript-eslint/no-explicit-any */
import type { AppData } from "../../types";
import {
  generateUUID,
  getHoldRowAmount,
  parseMoneyToNumber,
  removeVietnameseTones,
} from "./data-utils";
import { classifyHoldOperation, parseMonthPeriod } from "./bulk-payment-analytics";
import { markTransactionGenerated } from "./transaction-activity";
import { withTransactionMonthOriginal } from "./transaction-originals";
import { grossPayTotalsByMonth } from "./gross-pay";
import { grossPayReportTable } from "./gross-pay-snapshot";
import { parsePayrollMonth } from "./hold-carryover";
import { getDeductionsSourceMonth } from "./deductions-sheet-source";

export interface ReconciliationTotals {
  actual: number;
  expected: number;
  variance: number;
  grossPayTotal: number;
  deductionsTotal: number;
  hasActual: boolean;
  actualSource: 'batch-payment' | 'bank-ae' | 'missing';
}

type ReconciliationSource = Pick<
  AppData,
  "Sheet1_AE" | "Hold_AE" | "Bank_North_AE"
> & { globalMonth?: string } & Partial<Pick<
  AppData, "BankExport" | "TransactionActivity" | "TransactionMonthCache" | "SavedGrossPayByMonth"
>>;

interface ReconciliationActualSource {
  rows: AppData['BankExport']['data'];
  confirmed: boolean;
  allowMissingMonth?: boolean;
  available: boolean;
  source: ReconciliationTotals['actualSource'];
}

function readFirst(row: any, keys: string[]): unknown {
  for (const key of keys) {
    const value = row?.[key];
    if (value !== undefined && value !== null && String(value).trim() !== "") {
      return value;
    }
  }
  return "";
}

function matchesMonthValue(
  value: unknown,
  reportMonth: string,
  allowMissing: boolean,
): boolean {
  const target = parseMonthPeriod(reportMonth);
  if (!target) return false;
  const raw = String(value ?? "").trim();
  if (!raw) return allowMissing;
  return parseMonthPeriod(raw, target)?.key === target.key;
}

function holdRowMatchesReportMonth(row: any, reportMonth: string): boolean {
  return matchesMonthValue(
    readFirst(row, ["Tháng báo cáo", "_fileMonth", "Tháng", "Month"]),
    reportMonth,
    true,
  );
}

function bankRowMatchesReportMonth(row: any, reportMonth: string, allowMissing = true): boolean {
  const target = parseMonthPeriod(reportMonth);
  if (!target) return false;
  const fileMonth = String(row?._fileMonth ?? "").trim();
  if (fileMonth && parseMonthPeriod(fileMonth, target)?.key === target.key) {
    return true;
  }
  return matchesMonthValue(
    readFirst(row, [
      "Tháng báo cáo",
      "THÁNG BÁO CÁO",
      "_fileMonth",
      "Tháng",
      "THÁNG",
      "Month",
      "MONTH",
      "Kỳ báo cáo",
      "KY BAO CAO",
      "Report Month",
    ]),
    reportMonth,
    allowMissing,
  );
}

export interface DeductionReportEntry {
  type: "HOLD" | "ADD" | "CANCEL";
  amount: number;
  contribution: number;
  isPastMonth: boolean;
}

// Keep the displayed amount separate from its effect on payroll: CANCEL is display-only.
export function getDeductionReportEntry(row: any, reportMonth: string): DeductionReportEntry | null {
  if (!holdRowMatchesReportMonth(row, reportMonth)) return null;
  if (String(row?.["Lệnh"] || "").trim() === "-" || row?._dimmed) return null;
  const source = String(row?.["Sheet Source"] || "").toUpperCase();
  if (source.includes("SHEET 1") || source.includes("INTERN") || source.includes("REPORT")) return null;

  // The editable Nghiệp vụ value takes precedence over the imported sheet/status.
  const type = classifyHoldOperation(row);
  const target = parseMonthPeriod(reportMonth);
  if (!type || !target) return null;
  // A row just imported has no arising month yet; its sheet (Hold T11) has it.
  // Without it an old HOLD would be deducted a second time in this month.
  const occurrence = parseMonthPeriod(
    readFirst(row, ["Tháng phát sinh", "Trạng thái"]) || getDeductionsSourceMonth(row?.["Sheet Source"], row?.Note, reportMonth),
    target,
  );
  const isDifferentMonth = Boolean(occurrence && occurrence.key !== target.key);
  const isPastMonth = Boolean(occurrence && (occurrence.year < target.year ||
    (occurrence.year === target.year && occurrence.month < target.month)));
  const amount = (type === "ADD" ? 1 : -1) * Math.abs(getHoldRowAmount(row));
  return {
    type,
    amount,
    contribution: type === "CANCEL" || (type === "HOLD" && isDifferentMonth) ? 0 : amount,
    isPastMonth,
  };
}

export function getDeductionContribution(row: any, reportMonth: string): number {
  return getDeductionReportEntry(row, reportMonth)?.contribution ?? 0;
}

/** Confirmed Batch Payment is authoritative, including retained historical months. */
export function getReconciliationActualSource(
  appData: ReconciliationSource,
  reportMonth: string,
): ReconciliationActualSource {
  const target = parseMonthPeriod(reportMonth);
  if (!target) return { rows: [], confirmed: false, available: false, source: 'missing' };
  const active = parseMonthPeriod(
    appData.TransactionMonthCache?.activePeriod ||
      appData.globalMonth ||
      reportMonth,
  );
  const cached = appData.TransactionMonthCache?.months[target.key];
  if (cached?.masterDraft) {
    const rows = active?.key === target.key ? appData.BankExport?.data ?? cached.table.data : cached.table.data;
    return { rows, confirmed: false, available: true, allowMissingMonth: false, source: 'batch-payment' };
  }
  if (
    target &&
    active?.key === target.key &&
    appData.TransactionActivity?.lastAction === "saved" &&
    appData.BankExport &&
    (!appData.BankExport.data.length || appData.BankExport.data.some(row => bankRowMatchesReportMonth(row, reportMonth)))
  ) {
    return { rows: appData.BankExport.data, confirmed: true, available: true, source: 'batch-payment' };
  }
  if (cached?.activity?.lastAction === "saved" && (!cached.table.data.length ||
      cached.table.data.some(row => bankRowMatchesReportMonth(row, reportMonth))))
    return { rows: cached.table.data, confirmed: true, available: true, source: 'batch-payment' };

  const savedMonth = appData.TransactionMonthCache?.cloudMonths?.[target.key];
  if (savedMonth) return {rows: savedMonth.rows, confirmed: true, available: true, source: 'batch-payment'};

  if (appData.TransactionMonthCache?.pendingMaster?.[target.key]) {
    const rows = cached?.table.data || (active?.key === target.key ? appData.BankExport?.data : []) || [];
    return {rows, confirmed: false, available: Boolean(rows.length), source: rows.length ? 'batch-payment' : 'missing'};
  }

  const bankNorthRows = appData.Bank_North_AE?.data || [];
  const allowMissingMonth = active?.key === target.key;
  if (bankNorthRows.some((row) => bankRowMatchesReportMonth(row, reportMonth, allowMissingMonth))) {
    return { rows: bankNorthRows, confirmed: false, allowMissingMonth, available: true, source: 'bank-ae' };
  }

  // A retained month can outlive its imported Bank AE file. Restore its rows
  // even for older snapshots without activity metadata, without promoting a
  // generated/edited preview to confirmed payment or overriding a bank source.
  if (cached?.table.data.some(row => bankRowMatchesReportMonth(row, reportMonth)))
    return { rows: cached.table.data, confirmed: false, available: true, source: 'batch-payment' };

  // Unlabelled rows belong only to the active period. An empty current table
  // or a payment from another month cannot substitute for a retained month.
  const currentRows = appData.BankExport?.data || [];
  if (currentRows.some(row =>
    matchesMonthValue(
      readFirst(row, ["Tháng báo cáo", "_fileMonth", "Tháng", "Month"]),
      reportMonth,
      allowMissingMonth,
    ),
  )) {
    return { rows: currentRows, confirmed: false, allowMissingMonth, available: true, source: 'batch-payment' };
  }

  return { rows: [], confirmed: false, available: false, source: 'missing' };
}

function sumReconciliationActual(
  source: ReturnType<typeof getReconciliationActualSource>,
  reportMonth: string,
): number {
  return source.rows.reduce((sum: number, row: any) => {
    if (row?._isSubtotal || row?._isTotalRow) return sum;
    const matches = source.confirmed
      ? matchesMonthValue(
          readFirst(row, ["Tháng báo cáo", "_fileMonth", "Tháng", "Month"]),
          reportMonth,
          true,
        )
      : bankRowMatchesReportMonth(row, reportMonth, source.allowMissingMonth);
    if (!matches) return sum;
    return (
      sum +
      parseMoneyToNumber(
        readFirst(
          row,
          source.confirmed
            ? [
                "Payment Amount",
                "Amount",
                "TOTAL PAYMENT",
                "Số tiền",
                "Thành tiền",
              ]
            : [
                "TOTAL PAYMENT",
                "Payment Amount",
                "Amount",
                "Số tiền",
                "Thành tiền",
              ],
        ),
      )
    );
  }, 0);
}

export function calculateReconciliationTotals(
  appData: ReconciliationSource,
  reportMonth = appData.globalMonth || "03.2026",
): ReconciliationTotals {
  const month = parsePayrollMonth(reportMonth)?.dot;
  const grossRows = grossPayReportTable(appData, reportMonth)?.data || [];
  const grossByBusiness = month && grossPayTotalsByMonth(grossRows, month).get(month);
  const grossPayTotal = Array.from(grossByBusiness ? grossByBusiness.values() : []).reduce((sum, amount) => sum + amount, 0);

  const deductionsTotal = (appData.Hold_AE?.data || []).reduce(
    (sum: number, row: any) => sum + getDeductionContribution(row, reportMonth),
    0,
  );

  const source = getReconciliationActualSource(appData, reportMonth);
  const actual = sumReconciliationActual(source, reportMonth);
  const expected = grossPayTotal + deductionsTotal;

  return {
    actual,
    expected,
    variance: actual - expected,
    grossPayTotal,
    deductionsTotal,
    hasActual: source.available,
    actualSource: source.source,
  };
}

/** Per-period calculator for immutable tables: only changed deductions need reclassification. */
export function createReconciliationTotalsCalculator(reportMonth: string) {
  const emptyTable = { headers: [], data: [] };
  let grossSource: ReconciliationSource["Sheet1_AE"];
  let savedGross: ReconciliationSource["SavedGrossPayByMonth"];
  let actualRows: AppData["BankExport"]["data"] | undefined;
  let actualConfirmed: boolean | undefined;
  let actualAllowMissingMonth: boolean | undefined;
  let grossPayTotal = 0;
  let actual = 0;
  const contributions = new WeakMap<object, number>();
  return (appData: ReconciliationSource): ReconciliationTotals => {
    if (grossSource !== appData.Sheet1_AE || savedGross !== appData.SavedGrossPayByMonth) {
      grossSource = appData.Sheet1_AE;
      savedGross = appData.SavedGrossPayByMonth;
      grossPayTotal = calculateReconciliationTotals({ Sheet1_AE: grossSource, SavedGrossPayByMonth: savedGross, Hold_AE: emptyTable, Bank_North_AE: emptyTable }, reportMonth).grossPayTotal;
    }
    const source = getReconciliationActualSource(appData, reportMonth);
    if (actualRows !== source.rows || actualConfirmed !== source.confirmed || actualAllowMissingMonth !== source.allowMissingMonth) {
      actualRows = source.rows;
      actualConfirmed = source.confirmed;
      actualAllowMissingMonth = source.allowMissingMonth;
      actual = sumReconciliationActual(source, reportMonth);
    }
    const deductionsTotal = (appData.Hold_AE?.data || []).reduce((sum: number, row: any) => {
      if (!row || typeof row !== "object") return sum;
      let contribution = contributions.get(row);
      if (contribution === undefined) {
        contribution = getDeductionContribution(row, reportMonth);
        contributions.set(row, contribution);
      }
      return sum + contribution;
    }, 0);
    const expected = grossPayTotal + deductionsTotal;
    return { actual, expected, variance: actual - expected, grossPayTotal, deductionsTotal, hasActual: source.available, actualSource: source.source };
  };
}

export function buildBankExportRowsForMonth(
  appData: AppData,
  reportMonth = appData.globalMonth || "03.2026",
): any[] {
  const sourceRows = (appData.Bank_North_AE?.data || []).filter((row: any) =>
    bankRowMatchesReportMonth(row, reportMonth),
  );
  const sheetRows = appData.Sheet1_AE?.data || [];
  const byId = new Map<string, any>();
  const byName = new Map<string, any>();

  sheetRows.forEach((row: any) => {
    const info = {
      bank: String(row?.["Bank Name"] || "").trim(),
      month: String(row?.["Tháng"] || "").trim(),
    };
    const id = String(row?.["ID Number"] || row?.["Mã AE"] || "").trim();
    const name = removeVietnameseTones(row?.["Full name"] || "")
      .trim()
      .toUpperCase();
    if (id) byId.set(id, info);
    if (name) byName.set(name, info);
  });

  return sourceRows.map((row: any, index: number) => {
    const id = String(row?.["ID Number"] || row?.["Mã AE"] || "").trim();
    const name = removeVietnameseTones(row?.["Full name"] || "")
      .trim()
      .toUpperCase();
    const sheetInfo = byId.get(id) || byName.get(name) || {};
    const monthValue = String(
      row?._fileMonth || row?.["Tháng"] || sheetInfo.month || "",
    ).trim();
    const bankValue = String(
      row?._fileBank || sheetInfo.bank || "",
    )
      .trim()
      .toUpperCase();

    return {
      id: generateUUID(),
      "Payment Serial Number": index + 1,
      "Tháng báo cáo": reportMonth,
      "Transaction Type Code": "BT",
      "Payment Type": "",
      "Customer Reference No": "",
      "Beneficiary Account No.": String(row?.["Bank Account Number"] || ""),
      "Beneficiary Name": removeVietnameseTones(row?.["Full name"] || ""),
      "Document ID": String(
        row?.["ID Number"] ||
          row?.["Mã AE"] ||
          row?.["Mã ae"] ||
          row?.["Document ID"] ||
          row?.CCCD ||
          row?.ID ||
          "",
      ),
      "Place of Issue": "",
      "ID Issuance Date": "",
      "Beneficiary Bank Swift Code / IFSC Code": "",
      "Transaction Currency": "VND",
      "Payment Amount": parseMoneyToNumber(row?.["TOTAL PAYMENT"] || 0),
      "Charge Type": "OUR",
      "Payment details": `Intern ${bankValue} salary ${monthValue}`
        .replace(/\s+/g, " ")
        .trim(),
      "Beneficiary - Nick Name": "",
      "Beneficiary Addr. Line 1": "",
      "Beneficiary Addr. Line 2": "",
    };
  });
}

export function cacheActiveTransactionMonth(appData: AppData): AppData {
  const normalizedMonth = parseMonthPeriod(appData.globalMonth || "");
  if (!normalizedMonth) return appData;

  const period = normalizedMonth.key;
  return {
    ...appData,
    TransactionMonthCache: {
      ...appData.TransactionMonthCache,
      activePeriod: period,
      months: {
        ...(appData.TransactionMonthCache?.months || {}),
        [period]: {
          ...appData.TransactionMonthCache?.months[period],
          table: appData.BankExport,
          activity: appData.TransactionActivity,
        },
      },
    },
  };
}

export function syncReportingMonthReconciliation(
  appData: AppData,
  reportMonth: string,
): AppData {
  const normalizedMonth = parseMonthPeriod(reportMonth);
  if (!normalizedMonth) return appData;
  const month = `${String(normalizedMonth.month).padStart(2, "0")}.${normalizedMonth.year}`;
  const generatedAt = new Date().toISOString();
  const totals = calculateReconciliationTotals(appData, month);
  const period = normalizedMonth.key;
  const months = {...appData.TransactionMonthCache?.months};
  const currentTable = appData.BankExport || {headers: [], data: []};
  const groups = new Map<string, any[]>();
  for (const row of currentTable.data) {
    const rowPeriod = parseMonthPeriod(row['Tháng báo cáo'] || row._fileMonth)?.key;
    if (!rowPeriod) continue;
    const group = groups.get(rowPeriod) || [];
    group.push(row);
    groups.set(rowPeriod, group);
  }
  for (const [rowPeriod, rows] of groups) {
    months[rowPeriod] = {
      ...months[rowPeriod],
      table: groups.size === 1 ? currentTable : {...currentTable, data: rows},
      activity: appData.TransactionActivity,
    };
  }
  // Keep an intentionally emptied month empty when navigating away and back.
  if (!currentTable.data.length && appData.TransactionMonthCache?.activePeriod &&
      (appData.TransactionActivity?.lastAction === 'saved' || appData.TransactionActivity?.lastAction === 'edited')) {
    months[appData.TransactionMonthCache.activePeriod] = {
      ...months[appData.TransactionMonthCache.activePeriod],
      table: currentTable, activity: appData.TransactionActivity,
    };
  }
  const storedMonth = appData.TransactionMonthCache?.cloudMonths?.[period];
  const existing: (typeof months)[string] | undefined = months[period] || (storedMonth ? {table: {...currentTable, data: storedMonth.rows}, activity: {
    generatedAt: storedMonth.created_at, lastSavedAt: storedMonth.created_at, editCount: 0, saveVersion: 0, lastAction: 'saved' as const,
  }, cloudVersionId: storedMonth.id} : undefined);
  const pendingMaster = appData.TransactionMonthCache?.pendingMaster?.[period];
  const refreshedRows = pendingMaster ? [] : buildBankExportRowsForMonth(appData, month);
  // Only untouched generated data may be refreshed from Bank AE, and only
  // when that month still exists in the source. Never erase a cached historical
  // Batch Payment month merely because Bank North was reloaded without it.
  const keepExisting = Boolean(existing) && (
    existing?.masterDraft ||
    existing?.activity?.lastAction !== "generated" ||
    refreshedRows.length === 0
  );
  const table = keepExisting && existing
    ? existing.table
    : { ...currentTable, data: refreshedRows };
  const activity = keepExisting && existing
    ? existing.activity
    : markTransactionGenerated(appData, generatedAt);

  const next: AppData = {
    ...appData,
    globalMonth: month,
    BankExport: table,
    TransactionMonthCache: {
      ...appData.TransactionMonthCache,
      activePeriod: period,
      months: {...months, [period]: {...existing, table, activity}},
    },
    ReconciliationByMonth: {
      ...(appData.ReconciliationByMonth || {}),
      [month]: { ...totals, generatedAt },
    },
    TransactionActivity: activity,
    updatedAt: generatedAt,
  };
  return keepExisting ? next : withTransactionMonthOriginal(next, period, table);
}
