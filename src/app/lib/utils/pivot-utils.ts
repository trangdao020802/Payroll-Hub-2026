/* eslint-disable @typescript-eslint/no-explicit-any */
import {
  getBusinessFromL07,
  resolveMktRosterCenter,
  resolveSummerBonusCenterL07,
} from "./center-utils";
import { parsePayrollMonth } from "./hold-carryover";
import { normalizeGrossPaySpecialCenter, resolveMasterSpecialCenter } from "./master-special-centers";
import { parseMoneyToNumber } from "./data-utils";
import { grossPayRowAmount, grossPayRowVisible, grossPayTableMonth, normalizeGrossPayBusiness } from "./gross-pay";
import { isMktLocalPool, mktEmployeeId, mktRosterAmount } from "./master-mkt-roster";
import {
  normalizeProvinceName,
  provinceForBusiness,
  provinceForL07,
  provinceForRosterRow,
  provinceForRow,
  rosterRowTachTinh,
  type RowProvinceResolver,
} from "./province";

export const PIVOT_CACHE_VERSION = 16;
export const PIVOT_MKT_TYPE_CACHE_KEY = "pivot_master_mkt_type_data";
export const PIVOT_MKT_TYPE_CACHE_VERSION = 2;
export const PIVOT_SOURCE_MARKER_PREFIX = "__PIVOT_SOURCE__";
export const ZHN_SHARED_L07 = "ZHN0000.GY";
export const MKT_ROSTER_CODES = ["LDEC01", "LDEM01", "LPAR01", "LRET01", "MOTH01"];
const PIVOT_ROW_TOTAL = "__PIVOT_ROW_TOTAL__";
const STANDARD_GROSS_TYPES = new Set([
  "LXO", "EC", "PT-DEMO", "OTHER", "RENEWAL PROJECTS", "DISCOVERY CAMP",
  "SUMMER OUTING", "SUMMER INSTRUCTORS", "EXTRA SUMMER INSTRUCTORS", "EXTRA INSTRUCTORS",
  "EXCLUDE", "UNSPECIFIED", "CHÊNH LỆCH GROSS PAY", "CHÊNH LỆCH PHÂN BỔ MKT", "__PIVOT_GROSS_PAY_TOTAL__", PIVOT_ROW_TOTAL,
]);

export type PivotGroupedData = Record<
  string,
  Record<string, Record<string, Record<string, number>>>
>;

interface PivotRosterAllocation {
  employeeId: string;
  bu: string;
  l07: string;
  type: string;
  amount: number;
  /** TÁCH TỈNH of the Roster rows, else the province of the receiving center. */
  province?: string;
  /** The province came from a TÁCH TỈNH cell rather than the receiving center. */
  fromTachTinh?: boolean;
}

export interface PivotMktReconciliation {
  grossPay: number;
  roster: number;
  pendingGrossPay: number;
  mismatchedEmployees: number;
}

export interface PivotMktProvinceTotals {
  grossPay: number;
  roster: number;
}

/** The MKT Local North comparison of one month split by province ("" = not resolved). */
export interface PivotMktProvinceReconciliation {
  provinces: Record<string, PivotMktProvinceTotals>;
  /** Roster amount whose TÁCH TỈNH differs from the province of its Charge To Center. */
  conflictingRoster: number;
}

export interface PivotMktTypeCache {
  cacheVersion: number;
  groupedData: PivotGroupedData;
  typeColumns: string[];
  months: string[];
  updatedAt: number;
  manualMonths?: string[];
  allocationsByMonth?: Record<string, PivotRosterAllocation[]>;
}

export function normalizePivotL07(l07Raw: string): string {
  const l07 = String(l07Raw || "").trim();
  return resolveMasterSpecialCenter(l07)?.l07 || l07;
}

export function getPivotZhnSourceLabel(...sourceValues: unknown[]): string {
  for (const value of sourceValues) {
    const normalized = String(value || "").trim().toUpperCase();
    if (!normalized) continue;
    if (normalized.includes("CONTEST")) return "CONTEST";
    if (normalized.includes("CAMBRIDGE")) return "CAMBRIDGE";
  }
  return "";
}

export function markPivotZhnSource(
  values: Record<string, number>,
  l07Raw: string,
  ...sourceValues: unknown[]
): void {
  if (normalizePivotL07(l07Raw).toUpperCase() !== ZHN_SHARED_L07) return;
  const sourceLabel = getPivotZhnSourceLabel(l07Raw, ...sourceValues);
  if (!sourceLabel) return;
  values[`${PIVOT_SOURCE_MARKER_PREFIX}${sourceLabel}`] = 1;
}

export function getPivotSourceLabels(values: Record<string, number> = {}): string[] {
  const preferredOrder = ["CAMBRIDGE", "CONTEST"];
  return Object.keys(values || {})
    .filter((key) => key.startsWith(PIVOT_SOURCE_MARKER_PREFIX) && Number(values[key]) !== 0)
    .map((key) => key.slice(PIVOT_SOURCE_MARKER_PREFIX.length))
    .filter(Boolean)
    .sort((a, b) => {
      const aIndex = preferredOrder.indexOf(a);
      const bIndex = preferredOrder.indexOf(b);
      if (aIndex !== -1 || bIndex !== -1) {
        if (aIndex === -1) return 1;
        if (bIndex === -1) return -1;
        return aIndex - bIndex;
      }
      return a.localeCompare(b);
    });
}

export function getPivotRowTotal(values: Record<string, number>): number {
  return values[PIVOT_ROW_TOTAL] ?? Object.entries(values).reduce((sum, [type, amount]) =>
    type.startsWith(PIVOT_SOURCE_MARKER_PREFIX) ? sum : sum + Number(amount || 0), 0);
}

export function formatPivotTypeHeader(typeRaw: string): string {
  if (!typeRaw) return "UNSPECIFIED";
  let t = String(typeRaw).trim();
  if (!t || t.toUpperCase() === "N/A" || t.toUpperCase() === "NAN") return "UNSPECIFIED";

  // Strip prefix "CHARGE TO " or "CHARGE " (case insensitive)
  if (/^CHARGE\s+TO\s+/i.test(t)) {
    t = t.replace(/^CHARGE\s+TO\s+/i, "").trim();
  } else if (/^CHARGE\s+/i.test(t)) {
    t = t.replace(/^CHARGE\s+/i, "").trim();
  }

  const cleanUpper = t.toUpperCase();
  if (cleanUpper === "ADD" || cleanUpper === "CANCEL") return "EXCLUDE";
  if (cleanUpper === "CENTER MKT" || cleanUpper === "MKT LOCAL NORTH" || cleanUpper === "MKT LOCAL") return "MKT LOCAL";
  if (
    cleanUpper === "BONUS" ||
    cleanUpper === "EXTRA INSTRUCTORS" ||
    cleanUpper === "EXTRA INSTRUCTOR" ||
    cleanUpper === "EXTRA SUMMER INSTRUCTOR" ||
    cleanUpper === "EXTRA SUMMER INSTRUCTORS" ||
    cleanUpper === "SUMMER INSTRUCTORS BONUS" ||
    cleanUpper === "CHARGE TO EXTRA SUMMER INSTRUCTORS" ||
    cleanUpper === "CHARGE TO EXTRA INSTRUCTORS"
  ) {
    return "EXTRA SUMMER INSTRUCTORS";
  }
  if (!t) return "UNSPECIFIED";

  // The reference Master logic groups every Roster task into the five
  // standard payroll columns. Some source files contain a suffix/description
  // after the code, while older files only contain the four-letter prefix.
  // Canonicalize both variants so amounts cannot be split into hidden columns.
  if (cleanUpper.startsWith("LPAR")) return "LPAR01";
  if (cleanUpper.startsWith("LRET")) return "LRET01";
  if (cleanUpper.startsWith("LDEM")) return "LDEM01";
  if (cleanUpper.startsWith("LDEC")) return "LDEC01";
  if (cleanUpper.startsWith("MOTH")) return "MOTH01";

  return cleanUpper;
}

export function isMktRosterTypeColumn(typeRaw: string): boolean {
  return !!typeRaw && !typeRaw.startsWith(PIVOT_SOURCE_MARKER_PREFIX) &&
    !STANDARD_GROSS_TYPES.has(formatPivotTypeHeader(typeRaw));
}

const clonePivotGroupedData = (data: PivotGroupedData = {}): PivotGroupedData =>
  JSON.parse(JSON.stringify(data || {}));

export function normalizePivotMonth(value: unknown): string {
  const month = String(value || "").trim();
  return parsePayrollMonth(month.replace(/(\d)\s+((?:19|20)\d{2})$/, "$1.$2"))?.dot || month;
}

type PivotRowKey = { bu: string; l07: string; month: string };
const pivotProvinceKey = ({ bu, l07, month }: PivotRowKey) => [normalizePivotMonth(month), bu, l07].join("|");

/** Province of a Pivot Master row: the one typed in the table, else from its L07 or BU. */
export function pivotRowProvince(row: PivotRowKey, typed: Record<string, string> = {}): string {
  return typed[pivotProvinceKey(row)] || provinceForRow({ L07: row.l07, Business: row.bu });
}

/** Keep a province typed in Pivot Master. A cleared cell goes back to the automatic province. */
export function editPivotProvince(typed: Record<string, string> = {}, row: PivotRowKey, value: string): Record<string, string> {
  const next = { ...typed };
  const province = normalizeProvinceName(value);
  if (province && province !== pivotRowProvince(row)) next[pivotProvinceKey(row)] = province;
  else delete next[pivotProvinceKey(row)];
  return next;
}

/** Typed provinces without those of the given months. */
export function omitPivotProvinces(typed: Record<string, string> = {}, months: readonly string[]): Record<string, string> {
  const omitted = new Set(months.map(normalizePivotMonth));
  return Object.fromEntries(Object.entries(typed).filter(([key]) => !omitted.has(key.split("|")[0])));
}

export function omitPivotMonths(data: PivotGroupedData, months: readonly string[]): PivotGroupedData {
  if (months.length === 0) return data;
  const omitted = new Set(months.map(normalizePivotMonth));
  const result: PivotGroupedData = {};
  for (const [bu, centers] of Object.entries(data)) {
    for (const [l07, periods] of Object.entries(centers)) {
      const kept = Object.entries(periods).filter(([month]) => !omitted.has(normalizePivotMonth(month)));
      if (kept.length > 0) (result[bu] ??= {})[l07] = Object.fromEntries(kept);
    }
  }
  return result;
}

export function getPivotSourceKeys(data: PivotGroupedData): Record<string, string> {
  const rowsByMonth = new Map<string, string[]>();
  for (const [bu, centers] of Object.entries(data)) {
    for (const [l07, periods] of Object.entries(centers)) {
      for (const [month, values] of Object.entries(periods)) {
        const rows = rowsByMonth.get(month) ?? [];
        rows.push(JSON.stringify([bu, l07, Object.entries(values).sort(([a], [b]) => a.localeCompare(b))]));
        rowsByMonth.set(month, rows);
      }
    }
  }
  return Object.fromEntries([...rowsByMonth].map(([month, rows]) => [month, rows.sort().join("\n")]));
}

/** Manual Pivot edits are valid only while the source for that month still matches. */
export function reuseUnchangedPivotMonths(
  rebuilt: PivotGroupedData,
  sourceKeys: Record<string, string>,
  cached: PivotGroupedData,
  cachedSourceKeys: Record<string, string> | undefined,
  refreshMonths: readonly string[] = [],
): PivotGroupedData {
  if (!cachedSourceKeys) return rebuilt;
  const refresh = new Set(refreshMonths.map(normalizePivotMonth));
  const cachedMonths = getPivotDataMonths(cached);
  const preserved = new Set([...cachedMonths, ...Object.keys(cachedSourceKeys)].filter(month =>
    !refresh.has(month) && sourceKeys[month] === cachedSourceKeys[month],
  ));
  const result = omitPivotMonths(rebuilt, [...preserved]);
  const unchanged = omitPivotMonths(cached, cachedMonths.filter(month => !preserved.has(month)));
  for (const [bu, centers] of Object.entries(unchanged)) {
    const target = result[bu] ??= {};
    for (const [l07, periods] of Object.entries(centers)) {
      target[l07] = { ...target[l07], ...periods };
    }
  }
  return result;
}

export function requestPivotCacheMonthReset(month: string): void {
  try {
    const raw = localStorage.getItem('pivot_master_processed_data');
    if (!raw) return;
    const cache = JSON.parse(raw);
    if (cache?.cacheVersion === PIVOT_CACHE_VERSION) {
      const pending = Array.isArray(cache.resetMonths) ? cache.resetMonths : [];
      localStorage.setItem('pivot_master_processed_data', JSON.stringify({...cache, resetMonths: [...new Set([...pending, month])]}));
    }
  } catch {
    // A missing/invalid cache is rebuilt from Master when Pivot opens.
  }
}

export function getMasterRosterMonth(row: Record<string, unknown>, reportingMonth: string): string {
  return normalizePivotMonth(row._fileMonth || row.month || row["Tháng báo cáo"] || row["Tháng"] || reportingMonth);
}

// Legacy Master imports appended sources. Source rows are stored in import
// order, so keep the last identifiable file for each month as a whole.
function latestPivotRosterRows<T extends Record<string, unknown>>(rows: T[], reportingMonth: string): T[] {
  const latestSource = new Map<string, unknown>();
  const sourceKey = (row: Record<string, unknown>) => row._masterInputId || row._sourceFile;
  for (const row of rows) {
    if (row && sourceKey(row)) latestSource.set(getMasterRosterMonth(row, reportingMonth), sourceKey(row));
  }
  return rows.filter(row => {
    if (!row) return false;
    const latest = latestSource.get(getMasterRosterMonth(row, reportingMonth));
    return !latest || sourceKey(row) === latest;
  });
}

export function isMasterPivotRosterRow(row: Record<string, unknown>): boolean {
  return !!row && String(row._sourceFile || "").trim().toUpperCase() !== "MOCK_ROSTER.XLSX" &&
    !String(row._rowId || "").trim().toLowerCase().startsWith("mock-row-");
}

// Roster amount of one employee and month by province, TÁCH TỈNH cells kept
// apart from the receiving-center fallback.
interface RosterProvinceTally {
  tachTinh: Map<string, number>;
  center: Map<string, number>;
}

function tallyRosterProvince(
  tallies: Map<string, RosterProvinceTally>,
  key: string,
  province: string,
  amount: number,
  fromTachTinh: boolean,
) {
  if (!province) return;
  const tally = tallies.get(key) ?? { tachTinh: new Map(), center: new Map() };
  const target = fromTachTinh ? tally.tachTinh : tally.center;
  target.set(province, (target.get(province) ?? 0) + (Number.isFinite(amount) ? amount : 0));
  tallies.set(key, tally);
}

/**
 * One province per employee and month: the TÁCH TỈNH with the largest Roster
 * amount. Only when no row has TÁCH TỈNH, the receiving center's province.
 */
function rosterProvinceOf(tally: RosterProvinceTally | undefined): string {
  const provinces = tally?.tachTinh.size ? tally.tachTinh : tally?.center;
  let best = "";
  let bestAmount = -Infinity;
  for (const [province, amount] of provinces ?? []) {
    if (amount > bestAmount) [best, bestAmount] = [province, amount];
  }
  return best;
}

/**
 * Method 1 of the MKT Local North province split: the TÁCH TỈNH of the
 * employee's Roster rows for the row's month, as one province. Uses the same
 * Roster rows as the Pivot comparison.
 */
export function createMktRosterProvinceResolver(
  rows: readonly Record<string, unknown>[] = [],
  reportingMonth?: string,
): RowProvinceResolver {
  const activeMonth = normalizePivotMonth(reportingMonth || "03.2026");
  const tallies = new Map<string, RosterProvinceTally>();
  for (const row of latestPivotRosterRows(rows.filter(isMasterPivotRosterRow), activeMonth)) {
    const employeeId = mktEmployeeId(row);
    if (!employeeId) continue;
    const tachTinh = rosterRowTachTinh(row);
    tallyRosterProvince(tallies, `${getMasterRosterMonth(row, activeMonth)}|${employeeId}`,
      tachTinh || provinceForRosterRow(row), mktRosterAmount(row), !!tachTinh);
  }
  return (row) => {
    const employeeId = mktEmployeeId(row);
    return employeeId
      ? rosterProvinceOf(tallies.get(`${normalizePivotMonth(grossPayTableMonth(row, activeMonth))}|${employeeId}`))
      : "";
  };
}

const allocationProvince = ({ province, l07, bu }: PivotRosterAllocation) =>
  province || provinceForL07(l07) || provinceForBusiness(bu);

export function getPivotDataMonths(data: PivotGroupedData = {}): string[] {
  const months = new Set<string>();
  Object.values(data || {}).forEach((l07Rows) => {
    Object.values(l07Rows || {}).forEach((monthRows) => {
      Object.keys(monthRows || {}).forEach((month) => {
        const normalized = normalizePivotMonth(month);
        if (normalized) months.add(normalized);
      });
    });
  });
  return Array.from(months);
}

export function extractPivotMktTypeData(
  data: PivotGroupedData = {},
  knownTypeColumns: string[] = [],
): PivotMktTypeCache {
  const managedTypes = new Set(
    (knownTypeColumns || [])
      .map(formatPivotTypeHeader)
      .filter(isMktRosterTypeColumn),
  );
  const groupedData: PivotGroupedData = {};
  const months = new Set<string>();

  Object.entries(data || {}).forEach(([bu, l07Rows]) => {
    Object.entries(l07Rows || {}).forEach(([l07, monthRows]) => {
      const uL07 = String(l07).trim().toUpperCase();
      if (
        uL07.includes("MKT LOCAL NORTH") ||
        uL07.startsWith("MKT LOCAL") ||
        uL07.includes("MKT_LOCAL")
      ) {
        return;
      }
      Object.entries(monthRows || {}).forEach(([month, typeRows]) => {
        Object.entries(typeRows || {}).forEach(([rawType, rawAmount]) => {
          const type = formatPivotTypeHeader(rawType);
          if (!managedTypes.has(type) && !isMktRosterTypeColumn(type)) return;
          const amount = Number(rawAmount);
          if (!Number.isFinite(amount)) return;

          managedTypes.add(type);
          months.add(month);
          if (!groupedData[bu]) groupedData[bu] = {};
          if (!groupedData[bu][l07]) groupedData[bu][l07] = {};
          if (!groupedData[bu][l07][month]) groupedData[bu][l07][month] = {};
          groupedData[bu][l07][month][type] =
            (groupedData[bu][l07][month][type] || 0) + amount;
        });
      });
    });
  });

  return {
    cacheVersion: PIVOT_MKT_TYPE_CACHE_VERSION,
    groupedData,
    typeColumns: Array.from(managedTypes).sort(),
    months: Array.from(months).sort(),
    updatedAt: Date.now(),
  };
}

export function readPivotMktTypeCache(
  fallbackData: PivotGroupedData = {},
  fallbackTypeColumns: string[] = [],
): PivotMktTypeCache {
  try {
    if (typeof localStorage !== "undefined") {
      const cached = localStorage.getItem(PIVOT_MKT_TYPE_CACHE_KEY);
      if (cached) {
        const parsed = JSON.parse(cached);
        if (
          parsed?.cacheVersion === PIVOT_MKT_TYPE_CACHE_VERSION &&
          parsed.groupedData &&
          Array.isArray(parsed.typeColumns) &&
          Array.isArray(parsed.months)
        ) {
          // Validate that the cache contains only MKT Roster type columns and clean L07 rows
          const sanitizedGroupedData: PivotGroupedData = {};
          Object.entries(parsed.groupedData || {}).forEach(([bu, l07Rows]: [string, any]) => {
            Object.entries(l07Rows || {}).forEach(([l07, monthRows]: [string, any]) => {
              const uL07 = String(l07).trim().toUpperCase();
              if (
                uL07.includes("MKT LOCAL NORTH") ||
                uL07.startsWith("MKT LOCAL") ||
                uL07.includes("MKT_LOCAL")
              ) {
                return;
              }
              if (!sanitizedGroupedData[bu]) sanitizedGroupedData[bu] = {};
              sanitizedGroupedData[bu][l07] = monthRows;
            });
          });

          const sanitizedTypeColumns = parsed.typeColumns
            .map(formatPivotTypeHeader)
            .filter(isMktRosterTypeColumn);
          return {
            ...parsed,
            groupedData: sanitizedGroupedData,
            typeColumns: sanitizedTypeColumns,
          };
        }
      }
    }
  } catch (error) {
    console.warn("Không thể đọc cache TYPE MKT Local của Pivot Master", error);
  }

  // Keep the legacy Roster values after the derived Pivot cache is rebuilt.
  const migrated = extractPivotMktTypeData(fallbackData, fallbackTypeColumns);
  if (migrated.months.length > 0) writePivotMktTypeCache(migrated);
  return migrated;
}

export function writePivotMktTypeCache(cache: PivotMktTypeCache): void {
  try {
    if (typeof localStorage !== "undefined") {
      localStorage.setItem(PIVOT_MKT_TYPE_CACHE_KEY, JSON.stringify(cache));
    }
  } catch (error) {
    console.warn("Không thể lưu cache TYPE MKT Local của Pivot Master", error);
  }
}

export function updatePivotMktTypeCache(
  currentCache: PivotMktTypeCache,
  incomingData: PivotGroupedData,
  incomingTypeColumns: string[],
  affectedMonths: string[],
  manualUpload = false,
  incomingAllocations: Record<string, PivotRosterAllocation[]> = {},
): PivotMktTypeCache {
  const monthsToReplace = new Set(affectedMonths.map(normalizePivotMonth).filter(Boolean));
  if (monthsToReplace.size === 0) return currentCache;
  const groupedData = omitPivotMonths(currentCache.groupedData, [...monthsToReplace]);
  const allocationsByMonth = { ...currentCache.allocationsByMonth };
  for (const month of monthsToReplace) {
    delete allocationsByMonth[month];
    if (incomingAllocations[month]) allocationsByMonth[month] = incomingAllocations[month];
  }

  // CHỈ quản lý các cột TYPE của MKT Roster. Tuyệt đối không bao gồm LXO hay các cột Gross Pay khác!
  const managedTypes = new Set(
    [...(currentCache?.typeColumns || []), ...(incomingTypeColumns || [])]
      .map(formatPivotTypeHeader)
      .filter((type) => type && isMktRosterTypeColumn(type)),
  );

  Object.entries(incomingData || {}).forEach(([bu, l07Rows]) => {
    Object.entries(l07Rows || {}).forEach(([l07, monthRows]) => {
      const uL07 = String(l07).trim().toUpperCase();
      if (
        uL07.includes("MKT LOCAL NORTH") ||
        uL07.startsWith("MKT LOCAL") ||
        uL07.includes("MKT_LOCAL")
      ) {
        return;
      }
      Object.entries(monthRows || {}).forEach(([rawMonth, typeRows]) => {
        const month = normalizePivotMonth(rawMonth);
        if (!monthsToReplace.has(month)) return;
        Object.entries(typeRows || {}).forEach(([rawType, rawAmount]) => {
          const type = formatPivotTypeHeader(rawType);
          if (!managedTypes.has(type) || !isMktRosterTypeColumn(type)) return;
          const amount = Number(rawAmount);
          if (!Number.isFinite(amount)) return;

          if (!groupedData[bu]) groupedData[bu] = {};
          if (!groupedData[bu][l07]) groupedData[bu][l07] = {};
          if (!groupedData[bu][l07][month]) groupedData[bu][l07][month] = {};
          groupedData[bu][l07][month][type] =
            (groupedData[bu][l07][month][type] || 0) + amount;
        });
      });
    });
  });

  return {
    cacheVersion: PIVOT_MKT_TYPE_CACHE_VERSION,
    groupedData,
    typeColumns: Array.from(managedTypes).sort(),
    months: Array.from(
      new Set([...(currentCache?.months || []), ...monthsToReplace]),
    ).sort(),
    updatedAt: Date.now(),
    allocationsByMonth,
    manualMonths: [
      ...(currentCache.manualMonths || []).filter(month => !monthsToReplace.has(normalizePivotMonth(month))),
      ...(manualUpload ? monthsToReplace : []),
    ],
  };
}

export function applyPivotMktTypeCache(
  baseData: PivotGroupedData,
  cache: PivotMktTypeCache,
  affectedMonths?: readonly string[],
): PivotGroupedData {
  const result = clonePivotGroupedData(baseData || {});
  const managedTypes = new Set(
    (cache?.typeColumns || [])
      .map(formatPivotTypeHeader)
      .filter(isMktRosterTypeColumn),
  );
  const managedMonths = new Set((affectedMonths ?? cache?.months ?? []).map(normalizePivotMonth));

  // Chỉ xóa/cập nhật các cột TYPE MKT trong các tháng đã được quản lý.
  // Toàn bộ cột Gross Pay/Pivot khác (như LXO, EC, PT-DEMO,...) TUYỆT ĐỐI giữ nguyên 100%!
  Object.keys(result).forEach((bu) => {
    Object.keys(result[bu] || {}).forEach((l07) => {
      Object.entries(result[bu][l07] || {}).forEach(([month, typeRows]) => {
        if (!managedMonths.has(normalizePivotMonth(month))) return;
        Object.keys(typeRows || {}).forEach((rawType) => {
          const formatted = formatPivotTypeHeader(rawType);
          if (managedTypes.has(formatted) && isMktRosterTypeColumn(formatted)) {
            delete typeRows[rawType];
          }
        });
        if (Object.keys(typeRows || {}).length === 0) {
          delete result[bu][l07][month];
        }
      });
      if (Object.keys(result[bu][l07] || {}).length === 0) delete result[bu][l07];
    });
    if (Object.keys(result[bu] || {}).length === 0) delete result[bu];
  });

  Object.entries(cache?.groupedData || {}).forEach(([bu, l07Rows]) => {
    Object.entries(l07Rows || {}).forEach(([l07, monthRows]) => {
      const uL07 = String(l07).trim().toUpperCase();
      if (
        uL07.includes("MKT LOCAL NORTH") ||
        uL07.startsWith("MKT LOCAL") ||
        uL07.includes("MKT_LOCAL")
      ) {
        return;
      }
      Object.entries(monthRows || {}).forEach(([month, typeRows]) => {
        const normalizedMonth = normalizePivotMonth(month);
        if (affectedMonths && !managedMonths.has(normalizedMonth)) return;
        const resultMonths = result[bu]?.[l07];
        const matchingMonth = Object.keys(resultMonths || {}).find(key => normalizePivotMonth(key) === normalizedMonth);
        const targetMonth = matchingMonth || normalizedMonth;
        Object.entries(typeRows || {}).forEach(([rawType, rawAmount]) => {
          const type = formatPivotTypeHeader(rawType);
          if (!managedTypes.has(type) || !isMktRosterTypeColumn(type)) return;
          const amount = Number(rawAmount);
          if (!Number.isFinite(amount)) return;

          const center = ((result[bu] ??= {})[l07] ??= {});
          (center[targetMonth] ??= {})[type] = amount;
        });
      });
    });
  });

  return result;
}

export function sanitizePivotData(
  groupedData: Record<string, Record<string, Record<string, number>>>,
  typeColumns: string[] = []
) {
  const newGroupedData: Record<string, Record<string, Record<string, number>>> = {};
  const uniqueTypes = new Set<string>();

  if (groupedData) {
    Object.keys(groupedData).forEach(bu => {
      const buObj = groupedData[bu];
      if (!buObj) return;
      if (!newGroupedData[bu]) newGroupedData[bu] = {};

      Object.keys(buObj).forEach(l07 => {
        const l07Obj = buObj[l07];
        if (!l07Obj) return;
        if (!newGroupedData[bu][l07]) newGroupedData[bu][l07] = {};

        Object.keys(l07Obj).forEach(rawType => {
          const amount = l07Obj[rawType];
          if (!amount || isNaN(amount)) return;
          if (rawType.startsWith(PIVOT_SOURCE_MARKER_PREFIX)) {
            newGroupedData[bu][l07][rawType] = 1;
            return;
          }
          const cleanType = formatPivotTypeHeader(rawType);
          if (cleanType === "EXCLUDE" || cleanType === "ADD" || cleanType === "CANCEL") return;

          uniqueTypes.add(cleanType);

          if (!newGroupedData[bu][l07][cleanType]) {
            newGroupedData[bu][l07][cleanType] = 0;
          }
          newGroupedData[bu][l07][cleanType] += amount;
        });
      });
    });
  }

  if (typeColumns && typeColumns.length > 0) {
    typeColumns.forEach(t => {
      const clean = formatPivotTypeHeader(t);
      if (clean !== "EXCLUDE" && clean !== "ADD" && clean !== "CANCEL") {
        uniqueTypes.add(clean);
      }
    });
  }

  const sortedTypes = Array.from(uniqueTypes).sort((a, b) => {
    if (a === "MKT LOCAL") return -1;
    if (b === "MKT LOCAL") return 1;
    if (a === "UNSPECIFIED") return 1;
    if (b === "UNSPECIFIED") return -1;
    return a.localeCompare(b);
  });

  return {
    groupedData: newGroupedData,
    typeColumns: sortedTypes
  };
}

const KNOWN_NON_CHARGE_KEYS = new Set([
  "NO", "NO.", "ID NUMBER", "ID", "MÃ NV", "FULL NAME", "HỌ VÀ TÊN", "BANK ACCOUNT NUMBER", "BANK NAME",
  "CITAD CODE", "TAX CODE", "CONTRACT NO", "TOTAL PAYMENT", "TOTAL", "THỰC NHẬN", "CENTER", "MÃ TT", "TRUNG TÂM",
  "BUSINESS", "BU", "L07", "_RAWAE", "THÁNG", "THÁNG BÁO CÁO", "SALARY SCALE", "FROM", "TO", "TYPE", "TÊN FILE",
  "_FILEBANK", "_FILEMONTH", "_ROWID", "STATUS", "NOTE", "GHI CHÚ"
]);

const STANDARD_GROSS_PAY_CHARGES: { key: string; type: string }[] = [
  { key: "CHARGE TO LXO", type: "LXO" },
  { key: "CHARGE TO EC", type: "EC" },
  { key: "CHARGE TO PT-DEMO", type: "PT-DEMO" },
  { key: "Charge MKT Local", type: "MKT LOCAL" },
  { key: "CHARGE TO OTHER", type: "OTHER" },
  { key: "Charge Renewal Projects", type: "RENEWAL PROJECTS" },
  { key: "Charge Discovery Camp", type: "DISCOVERY CAMP" },
  { key: "Charge Summer Outing", type: "SUMMER OUTING" },
  { key: "Charge Summer Instructors", type: "SUMMER INSTRUCTORS" },
  { key: "Extra Summer Instructors", type: "EXTRA SUMMER INSTRUCTORS" },
  { key: "CHARGE TO EXTRA SUMMER INSTRUCTORS", type: "EXTRA SUMMER INSTRUCTORS" },
  { key: "Charge Extra Summer Instructors", type: "EXTRA SUMMER INSTRUCTORS" },
  { key: "Extra Instructors", type: "EXTRA SUMMER INSTRUCTORS" },
  { key: "CHARGE TO EXTRA INSTRUCTORS", type: "EXTRA SUMMER INSTRUCTORS" },
  { key: "BONUS", type: "EXTRA SUMMER INSTRUCTORS" },
];

function rosterAllocationsByMonth(rows: Record<string, unknown>[], reportingMonth: string) {
  const months: Record<string, Map<string, PivotRosterAllocation>> = {};
  for (const row of latestPivotRosterRows(rows.filter(isMasterPivotRosterRow), reportingMonth)) {
    const source = String(row.center || row.Center || row.maAE || row.L07 || row.l07 || "").trim();
    const classCenter = isMktLocalPool(source) ? row.class || row.Class || row.classCode : undefined;
    const center = String(row.chargeToCenterCode || row.chargeToCenterMkt || row["Charge To Center MKT"] ||
      row["Charge to Center MKT"] || row["CHARGE TO CENTER MKT"] || row["Charge to Center"] ||
      row["Charge To Center"] || row["CHARGE TO CENTER"] || classCenter || row.Center || "").trim();
    const target = resolveMktRosterCenter(center);
    const l07 = String(target.l07 || row.l07 || row.L07 || "").trim();
    if (!l07 || l07.toUpperCase() === "UNKNOWN" || isMktLocalPool(l07)) continue;

    const rawType = row.type || row.Type || row.TYPE || row.taskType || row["LOẠI"] || row["Phân loại"] || row["Nghiệp vụ"] || "MKT LOCAL";
    const code = formatPivotTypeHeader(String(rawType));
    const type = ["LXO", "EC", "PT-DEMO", "OTHER"].includes(code) ? "MKT LOCAL" : code;
    if (!isMktRosterTypeColumn(type)) continue;
    const amount = mktRosterAmount(row);
    if (!Number.isFinite(amount)) continue;

    const business = String(target.business || row.bu || row.Business || row.business || getBusinessFromL07(l07));
    const bu = resolveMasterSpecialCenter(l07, business)?.business || normalizeGrossPayBusiness(business);
    const month = getMasterRosterMonth(row, reportingMonth);
    const employeeId = mktEmployeeId(row);
    const tachTinh = rosterRowTachTinh(row);
    const province = tachTinh || provinceForRosterRow({ ...row, l07, business: bu });
    const allocations = months[month] ??= new Map();
    const key = JSON.stringify([employeeId, bu, l07, type, province, !!tachTinh]);
    const entry = allocations.get(key) ?? {
      employeeId, bu, l07, type, amount: 0, ...(province ? { province } : {}), ...(tachTinh ? { fromTachTinh: true } : {}),
    };
    entry.amount += amount;
    allocations.set(key, entry);
  }
  return Object.fromEntries(Object.entries(months).map(([month, allocations]) => [month, [...allocations.values()]]));
}

export function buildPivotFromAppData(
  sheet1Rows: Record<string, unknown>[] = [],
  _holdRows: Record<string, unknown>[] = [],
  rosterRows: Record<string, unknown>[] = [],
  reportingMonth?: string,
  { savedRoster }: { savedRoster?: PivotMktTypeCache } = {},
) {
  void _holdRows;
  const newGroupedData: PivotGroupedData = {};
  const uniqueTypes = new Set<string>();
  const activeReportingMonth = normalizePivotMonth(reportingMonth || "03.2026");
  const allocationsByMonth = savedRoster
    ? { ...savedRoster.allocationsByMonth }
    : rosterAllocationsByMonth(rosterRows, activeReportingMonth);
  // Older manual uploads saved only the aggregate by receiving center.
  for (const [bu, centers] of Object.entries(savedRoster?.groupedData ?? {})) {
    for (const [l07, periods] of Object.entries(centers)) {
      if (isMktLocalPool(l07)) continue;
      for (const [monthLabel, types] of Object.entries(periods)) {
        const month = normalizePivotMonth(monthLabel);
        if (savedRoster?.allocationsByMonth?.[month]) continue;
        const allocations = allocationsByMonth[month] ??= [];
        for (const [name, value] of Object.entries(types)) {
          const type = formatPivotTypeHeader(name);
          const amount = Number(value);
          if (isMktRosterTypeColumn(type) && Number.isFinite(amount)) allocations.push({ employeeId: "", bu, l07, type, amount });
        }
      }
    }
  }

  const mktReconciliation: Record<string, PivotMktReconciliation> = {};
  const mktProvinceReconciliation: Record<string, PivotMktProvinceReconciliation> = {};
  const provinceComparisonFor = (month: string) =>
    mktProvinceReconciliation[month] ??= { provinces: {}, conflictingRoster: 0 };
  const addProvinceAmount = (month: string, province: string, side: keyof PivotMktProvinceTotals, amount: number) => {
    const totals = provinceComparisonFor(month).provinces[province] ??= { grossPay: 0, roster: 0 };
    totals[side] += amount;
  };
  // Roster provinces of each employee, to place their pooled Gross Pay.
  const rosterProvinceTallies = new Map<string, RosterProvinceTally>();
  const coverageByMonth = new Map<string, { ids: Set<string>; hasUnknown: boolean }>();
  const employeeDifferences = new Map<string, Map<string, number>>();
  const comparisonFor = (month: string) =>
    mktReconciliation[month] ??= { grossPay: 0, roster: 0, pendingGrossPay: 0, mismatchedEmployees: 0 };
  const recordEmployee = (month: string, employeeId: string, amount: number) => {
    if (!employeeId) return;
    const differences = employeeDifferences.get(month) ?? new Map<string, number>();
    differences.set(employeeId, (differences.get(employeeId) ?? 0) + amount);
    employeeDifferences.set(month, differences);
  };
  for (const [month, allocations] of Object.entries(allocationsByMonth)) {
    const comparison = comparisonFor(month);
    const ids = new Set<string>();
    let hasUnknown = false;
    for (const allocation of allocations) {
      const { employeeId, amount } = allocation;
      if (employeeId) ids.add(employeeId);
      else hasUnknown = true;
      comparison.roster += amount;
      recordEmployee(month, employeeId, amount);
      const province = allocationProvince(allocation);
      addProvinceAmount(month, province, "roster", amount);
      const centerProvince = provinceForL07(allocation.l07);
      if (allocation.province && centerProvince && allocation.province !== centerProvince) {
        provinceComparisonFor(month).conflictingRoster += amount;
      }
      if (employeeId) {
        tallyRosterProvince(rosterProvinceTallies, `${month}|${employeeId}`, province, amount, !!allocation.fromTachTinh);
      }
    }
    if (allocations.length) coverageByMonth.set(month, { ids, hasUnknown });
  }

  const addAmount = (
    buRaw: string,
    l07Raw: string,
    monthRaw: string,
    typeRaw: string,
    amount: number,
    sourceRaw?: unknown,
  ) => {
    if (!Number.isFinite(amount) || (amount === 0 && typeRaw !== PIVOT_ROW_TOTAL)) return;
    let bu = (buRaw || "").trim().toUpperCase();
    const sourceMonth = (monthRaw || "").trim();
    let month = sourceMonth || activeReportingMonth || "03.2026";

    // Sanity check: swap if BU is a month format (e.g. 03.2026, 03/2026, THÁNG 3) or month is a known BU
    const isMonthStr = (s: string) => /^\d{1,2}[./-]\d{2,4}$/.test(s) || /^(THÁNG|THANG|MONTH)\b/i.test(s);
    const isKnownBU = (s: string) => ["AHN", "EC", "LXO", "OTHER", "AFL", "AEC", "KINDY", "PRIMARY", "SECONDARY", "MKT"].includes(s.toUpperCase());

    if (isMonthStr(bu) || (isKnownBU(sourceMonth) && !isKnownBU(bu))) {
      const temp = bu;
      bu = sourceMonth.toUpperCase();
      month = temp;
    }

    bu = isMonthStr(bu) ? "OTHER" : normalizeGrossPayBusiness(bu);

    const specialCenter = resolveMasterSpecialCenter(l07Raw, bu);
    const l07 = specialCenter?.l07 || normalizePivotL07((l07Raw || "UNKNOWN").trim());
    if (specialCenter) bu = specialCenter.business;
    month = normalizePivotMonth(month);
    const type = formatPivotTypeHeader(typeRaw);

    if (type === "EXCLUDE" || type === "ADD" || type === "CANCEL") return;

    if (type !== PIVOT_ROW_TOTAL) uniqueTypes.add(type);

    if (!newGroupedData[bu]) newGroupedData[bu] = {};
    if (!newGroupedData[bu][l07]) newGroupedData[bu][l07] = {};
    if (!newGroupedData[bu][l07][month]) newGroupedData[bu][l07][month] = {};
    markPivotZhnSource(newGroupedData[bu][l07][month], l07, sourceRaw);
    if (!newGroupedData[bu][l07][month][type]) newGroupedData[bu][l07][month][type] = 0;
    newGroupedData[bu][l07][month][type] += amount;
  };

  type GrossPayEntry = {
    bu: string;
    l07: string;
    month: string;
    source: unknown;
    amounts: Record<string, number>;
    total: number;
  };
  const addGrossPay = ({ bu, l07, month, source, amounts, total }: GrossPayEntry) => {
    if (total === 0 && Object.keys(amounts).length === 0) return;
    for (const [type, amount] of Object.entries(amounts)) addAmount(bu, l07, month, type, amount, source);
    addAmount(bu, l07, month, PIVOT_ROW_TOTAL, total, source);
  };

  sheet1Rows.forEach((sourceRow) => {
    if (!sourceRow || sourceRow._isSubtotal || sourceRow._isTotalRow) return;
    const row = normalizeGrossPaySpecialCenter(sourceRow);
    const rawL07 = String(row["L07"] || row["Center"] || row["CHARGE TO CENTER"] || "").trim();
    const isSummerBonusRow = [
      "Extra Summer Instructors",
      "CHARGE TO EXTRA SUMMER INSTRUCTORS",
      "Charge Extra Summer Instructors",
      "Extra Instructors",
      "CHARGE TO EXTRA INSTRUCTORS",
      "BONUS",
    ].some((key) => parseMoneyToNumber(row[key]) !== 0) ||
      String(row["Note"] || row["Sheet Source"] || "").toUpperCase().includes("SUMMER BONUS");
    const summerCenter = isSummerBonusRow && !resolveMasterSpecialCenter(rawL07)
      ? resolveSummerBonusCenterL07(rawL07)
      : null;
    const mappedL07 = summerCenter?.l07 || normalizePivotL07(rawL07);
    const isLocalPool = isMktLocalPool(mappedL07);
    // Some Gross Pay imports store NTW under the generic MKT L07 but retain
    // the original Center. It still funds NTW, not the rest of MKT Local.
    const isNtw = mappedL07.toUpperCase() === "NTW" || (isLocalPool &&
      [row._rawAE, row.Center, row.CENTER, row["Mã ae"]].some(value => String(value || "").trim().toUpperCase() === "NTW"));
    const l07 = isNtw ? "NTW" : mappedL07;
    const bu = normalizeGrossPayBusiness(summerCenter?.business || row["Business"] || row["BU"]);
    const sourceCenter =
      row["_rawAE"] ||
      row["Center"] ||
      row["CENTER"] ||
      row["Mã ae"] ||
      row["MÃ AE"] ||
      row["Note"] ||
      rawL07;
    const month = grossPayTableMonth(row, activeReportingMonth);
    // A recorded Gross Pay row with a blank amount contributes zero in the
    // table. Raw, charge-only worksheets can still fall back to their charges.
    const totalPay = grossPayRowAmount(row) ?? (grossPayRowVisible(row) ? 0 : undefined);
    const isPool = isLocalPool || isNtw;

    const amounts: Record<string, number> = {};
    let charges = 0;
    const addCharge = (key: string, type: string) => {
      if (Object.prototype.hasOwnProperty.call(amounts, type) || type === "EXCLUDE") return;
      const amount = parseMoneyToNumber(row[key]);
      if (amount === 0) return;
      amounts[type] = amount;
      charges += amount;
    };

    // 1. First process standard Gross Pay charge columns
    STANDARD_GROSS_PAY_CHARGES.forEach(({ key, type }) => addCharge(key, type));

    // 2. Check if row contains any other non-standard charge columns
    Object.keys(row).forEach((key) => {
      const uKey = key.toUpperCase().trim();
      if (KNOWN_NON_CHARGE_KEYS.has(uKey)) return;
      if (
        uKey.includes("CENTER") ||
        uKey.includes("TRUNG TÂM") ||
        uKey.includes("NOTE") ||
        uKey.includes("STATUS") ||
        uKey.includes("ACCOUNT") ||
        uKey.includes("NAME") ||
        uKey.includes("CODE")
      ) return;

      if (
        uKey.includes("CHARGE") ||
        uKey.startsWith("LDEC") ||
        uKey.startsWith("LDEM") ||
        uKey.startsWith("LPAR") ||
        uKey.startsWith("LRET") ||
        uKey.startsWith("MOTH")
      ) {
        addCharge(key, formatPivotTypeHeader(key));
      }
    });

    const total = totalPay ?? charges;
    if (Object.keys(amounts).length === 0 && total !== 0) {
      const type = formatPivotTypeHeader(String(row.Type || row["LOẠI"] || row["Phân loại"] || row["Nghiệp vụ"] || ""));
      amounts[isPool && type === "UNSPECIFIED" ? "MKT LOCAL" : type === "EXCLUDE" ? "UNSPECIFIED" : type] = total;
    }
    const entry = { bu, l07, month, source: sourceCenter, amounts, total };
    if (!isPool) {
      addGrossPay(entry);
      return;
    }
    const { OTHER: other = 0, "MKT LOCAL": mkt = 0, ...otherCharges } = amounts;
    const hasOtherCharges = Object.keys(otherCharges).length > 0;
    const pooledAmount = hasOtherCharges ? other + mkt : total;
    if (pooledAmount === 0) {
      addGrossPay(entry);
      return;
    }

    const employeeId = mktEmployeeId(row);
    const coverage = coverageByMonth.get(month);
    const comparison = comparisonFor(month);
    comparison.grossPay += pooledAmount;
    recordEmployee(month, employeeId, -pooledAmount);
    if (!coverage || (!coverage.hasUnknown && employeeId && !coverage.ids.has(employeeId))) {
      comparison.pendingGrossPay += pooledAmount;
    }
    // The same single province as the Gross Pay table's Tỉnh column: the Mã AE
    // (method 2), else the employee's TÁCH TỈNH (method 1).
    const province = provinceForRow(row) ||
      rosterProvinceOf(rosterProvinceTallies.get(`${normalizePivotMonth(month)}|${employeeId}`));
    addProvinceAmount(month, province, "grossPay", pooledAmount);
    // The consolidated MKT charge is only a comparison source. Retain the
    // row's other charges and add MKT amounts from Roster below.
    addGrossPay({ ...entry, amounts: hasOtherCharges ? otherCharges : {}, total: total - pooledAmount });
  });

  for (const [month, allocations] of Object.entries(allocationsByMonth)) {
    if (!allocations.length) continue;
    MKT_ROSTER_CODES.forEach(code => uniqueTypes.add(code));
    for (const { bu, l07, type, amount } of allocations) {
      addAmount(bu, l07, month, type, amount, l07);
      addAmount(bu, l07, month, PIVOT_ROW_TOTAL, amount, l07);
    }
  }
  for (const [month, differences] of employeeDifferences) {
    if (coverageByMonth.get(month)?.hasUnknown) continue;
    for (const amount of differences.values()) {
      if (Math.abs(amount) > 0.000001) comparisonFor(month).mismatchedEmployees++;
    }
  }

  const priorityOrder = [
    "MKT LOCAL",
    "LXO",
    "EC",
    "PT-DEMO",
    "LDEC01",
    "LDEM01",
    "LPAR01",
    "LRET01",
    "MOTH01",
    "RENEWAL PROJECTS",
    "DISCOVERY CAMP",
    "SUMMER OUTING",
    "SUMMER INSTRUCTORS",
    "EXTRA SUMMER INSTRUCTORS",
    "OTHER",
  ];

  const sortedTypes = Array.from(uniqueTypes).sort((a, b) => {
    if (a === "UNSPECIFIED") return 1;
    if (b === "UNSPECIFIED") return -1;
    const idxA = priorityOrder.indexOf(a);
    const idxB = priorityOrder.indexOf(b);
    if (idxA !== -1 && idxB !== -1) return idxA - idxB;
    if (idxA !== -1) return -1;
    if (idxB !== -1) return 1;
    return a.localeCompare(b);
  });

  return {
    groupedData: newGroupedData,
    typeColumns: sortedTypes,
    mktReconciliation,
    mktProvinceReconciliation,
    allocationsByMonth,
  };
}

export function replacePivotRosterMonths(
  cache: PivotMktTypeCache,
  rows: Record<string, unknown>[],
  reportingMonth: string,
  months: string[],
  manualUpload = false,
): PivotMktTypeCache {
  if (!months.length) return cache;
  const pivot = buildPivotFromAppData([], [], rows, reportingMonth);
  return updatePivotMktTypeCache(cache, pivot.groupedData, pivot.typeColumns, months, manualUpload, pivot.allocationsByMonth);
}

export function refreshPivotRosterCache(
  cache: PivotMktTypeCache,
  rows: Record<string, unknown>[],
  reportingMonth: string,
  forceMonths: readonly string[] = [],
): PivotMktTypeCache {
  const roster = rows.filter(isMasterPivotRosterRow);
  const months = [...new Set(roster.map(row => getMasterRosterMonth(row, reportingMonth)))].filter(month =>
    forceMonths.includes(month) || !cache.manualMonths?.includes(month),
  );
  return replacePivotRosterMonths(cache, roster, reportingMonth, months);
}
