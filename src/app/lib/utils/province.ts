import { mapL07 } from "./center-utils";
import { parseMoneyToNumber } from "./data-utils";
import { grossPayRowAmount, grossPayTableMonth } from "./gross-pay";
import { isMktLocalPool } from "./master-mkt-roster";

/** Column shown beside L07 in every Master table: derived from L07 unless a province was typed in it. */
export const PROVINCE_COLUMN = "Tỉnh";

/** Province of each L07 used by Bulk Payment (business list, 2026). */
export const PROVINCE_BY_L07: Readonly<Record<string, string>> = Object.freeze({
  AA: "AA",
  "BN0001.LTT": "BẮC NINH",
  "BN0002.TSN": "BẮC NINH",
  CAMBRIDGE: "CAMBRIDGE",
  CONTEST: "CONTEST",
  "HN0001.PHY": "HÀ NỘI",
  "HN0002.THA": "HÀ NỘI",
  "HN0003.HQV": "HÀ NỘI",
  "HN0004.LGI": "HÀ NỘI",
  "HN0005.NVL": "HÀ NỘI",
  "HN0007.VQN": "HÀ NỘI",
  "HN0010.MDH": "HÀ NỘI",
  "HN0012.NHT": "HÀ NỘI",
  "HN0014.TMI": "HÀ NỘI",
  "HN0015.VPU": "HÀ NỘI",
  "HN0016.PDP": "HÀ NỘI",
  "HN0017.HNI": "HÀ NỘI",
  "HN0018.VTP": "HÀ NỘI",
  "HN0019.NTN": "HÀ NỘI",
  "HN0021.NGD": "HÀ NỘI",
  "HN0022.NVO": "HÀ NỘI",
  "HN0023.LDM": "HÀ NỘI",
  "HN0024.TCY": "HÀ NỘI",
  "HN0025.LTT": "HÀ NỘI",
  "HN0026.VHG": "HÀ NỘI",
  "HN0027.OPK": "HÀ NỘI",
  "HN0028.PVD": "HÀ NỘI",
  "HN0029.VPH": "HÀ NỘI",
  "HN0030.AKH": "HÀ NỘI",
  "HN0031.AHG": "HÀ NỘI",
  "HN0032.LLQ": "HÀ NỘI",
  "HN0033.DAH": "HÀ NỘI",
  "HN0034.HTN": "HÀ NỘI",
  "HN0200.ASP": "HÀ NỘI",
  "HY0001.ECP": "HƯNG YÊN",
  "QN0001.HLG": "QUẢNG NINH",
  "VIN001.CTG": "NGHỆ AN",
  "VP0001.PCT": "VĨNH PHÚC",
  "HP0001.LHP": "HẢI PHÒNG",
  "HP0002.HBT": "HẢI PHÒNG",
  "HP0003.VIN": "HẢI PHÒNG",
  "Hai Phong": "HẢI PHÒNG",
  "PT0001.HVG": "PHÚ THỌ",
  "TH0001.TPU": "THANH HÓA",
  "TN0001.LNQ": "THÁI NGUYÊN",
});

// Only BUs that cover exactly one province. AHN spans several provinces.
const PROVINCE_BY_BU: Readonly<Record<string, string>> = Object.freeze({
  AHP: "HẢI PHÒNG",
  AHN_HP: "HẢI PHÒNG",
  ATH: "THANH HÓA",
  ATN: "THÁI NGUYÊN",
  APT: "PHÚ THỌ",
});

const plainUpper = (value: unknown) => String(value ?? "")
  .normalize("NFD")
  .replace(/[\u0300-\u036f]/g, "")
  .replace(/[Đđ]/g, "D")
  .toUpperCase();

const centerKey = (value: unknown) => plainUpper(value).replace(/[^A-Z0-9]/g, "");

/** Shown after a Tỉnh cell is cleared. */
export const PROVINCE_CLEAR_NOTE = "Tỉnh đã quay về giá trị tự động theo L07.";

export const PROVINCE_NAMES = [
  "HÀ NỘI", "BẮC NINH", "HƯNG YÊN", "QUẢNG NINH", "VĨNH PHÚC",
  "NGHỆ AN", "HẢI PHÒNG", "PHÚ THỌ", "THANH HÓA", "THÁI NGUYÊN",
];

const provinceNameByKey = new Map<string, string>([
  ...PROVINCE_NAMES.map(name => [centerKey(name), name] as [string, string]),
  ["HN", "HÀ NỘI"], ["BN", "BẮC NINH"], ["HY", "HƯNG YÊN"], ["QN", "QUẢNG NINH"], ["VP", "VĨNH PHÚC"],
  ["NA", "NGHỆ AN"], ["VINH", "NGHỆ AN"], ["HP", "HẢI PHÒNG"], ["PT", "PHÚ THỌ"], ["TH", "THANH HÓA"], ["TN", "THÁI NGUYÊN"],
]);

/**
 * Canonical province name from a free-text value such as the Roster's TÁCH TỈNH
 * cell: "ha noi", "Hà Nội", "TP Hải Phòng", "Thanh Hoá" and "HN" all match.
 * Unknown text is kept, upper-cased, so it still shows in reconciliation.
 */
export function normalizeProvinceName(value: unknown): string {
  const text = String(value ?? "").trim().replace(/\s+/g, " ");
  if (!text) return "";
  const key = centerKey(text);
  return provinceNameByKey.get(key) ||
    provinceNameByKey.get(key.replace(/^(?:TINH|THANHPHO|TP)(?=[A-Z])/, "")) ||
    text.toLocaleUpperCase("vi");
}

// Mã AE of a MKT Local row in FINAL NORTH Sheet 1 that already names its province.
const PROVINCE_BY_MKT_AE: Readonly<Record<string, string>> = Object.freeze({
  HN: "HÀ NỘI",
  HY: "HƯNG YÊN",
  BN: "BẮC NINH",
  QN: "QUẢNG NINH",
  VP: "VĨNH PHÚC",
  VINH: "NGHỆ AN",
  VIN: "NGHỆ AN",
  NA: "NGHỆ AN",
  HP: "HẢI PHÒNG",
});

/** "MKT HN" → HÀ NỘI … "MKT HP" (and its L07 MKT LOCAL NORTH_HP) → HẢI PHÒNG. Blank otherwise. */
export function provinceForMktAe(value: unknown): string {
  const name = plainUpper(value).replace(/[^A-Z0-9]+/g, " ").trim();
  const match = name.match(/^MKT(?: LOCAL NORTH)? (VINH|VIN|HN|HY|BN|QN|VP|NA|HP)\d*(?: |$)/);
  return match ? PROVINCE_BY_MKT_AE[match[1]] : "";
}

const provinceByKey = new Map(Object.entries(PROVINCE_BY_L07).map(([l07, province]) => [centerKey(l07), province]));

function provinceForSingleL07(value: string): string {
  const key = centerKey(value);
  if (!key) return "";
  // Exact codes first: the alias resolver folds CAMBRIDGE and CONTEST into one center.
  const exact = provinceByKey.get(key);
  if (exact) return exact;
  return provinceByKey.get(centerKey(mapL07(value))) || "";
}

const joinUnique = (values: Iterable<string>) => [...new Set([...values].filter(Boolean))].join(" / ");

/** Province of an L07 value (or a list such as "HN0001.PHY, BN0001.LTT"). Blank when unknown. */
export function provinceForL07(value: unknown): string {
  const text = String(value ?? "").trim();
  if (!text) return "";
  const whole = provinceForSingleL07(text);
  if (whole) return whole;
  return joinUnique(text.split(/[,;+/\n]+/).map(part => provinceForSingleL07(part.trim())));
}

export function provinceForBusiness(value: unknown): string {
  return PROVINCE_BY_BU[String(value ?? "").trim().toUpperCase()] || "";
}

type Row = Record<string, unknown>;

/** Province of a MKT Local North row taken from the Roster (method 1). */
export type RowProvinceResolver = (row: Row) => string;

const rowL07 = (row: Row) => row.L07 ?? row.l07 ?? row["Mã L07"];
const rowBusiness = (row: Row) => row.Business ?? row.BU ?? row.business ?? row.bu;

const MKT_AE_FIELDS = ["_rawAE", "Mã AE", "Mã ae", "MÃ AE", "AE Code", "AE CODE", "Center", "CENTER", "CHARGE TO CENTER"];
const mktCenters = (row: Row) => [rowL07(row), ...MKT_AE_FIELDS.map(field => row[field])];

/** A Gross Pay or Deductions row charged to the MKT Local North pool rather than a center. */
export function isMktProvinceRow(row: Row): boolean {
  return mktCenters(row).some(isMktLocalPool);
}

/** Method 2: a MKT row whose Mã AE (or L07) names its province. */
export function provinceForMktRow(row: Row): string {
  for (const center of mktCenters(row)) {
    const province = provinceForMktAe(center);
    if (province) return province;
  }
  return "";
}

const PROVINCE_OVERRIDE = "_provinceOverride";
const SPLIT_PROVINCE_OVERRIDES = "_provinceSplitOverrides";
/** On a province row of a split transfer: the automatic provinces its share comes from. */
export const SPLIT_AUTO_PROVINCES = "_provinceSplitAuto";

const typedProvince = (row: Row) => String(row[PROVINCE_OVERRIDE] ?? "").trim();

/**
 * Keep a province typed in the Tỉnh cell. A cleared cell goes back to the automatic
 * province; typing the province the table already shows changes nothing.
 */
export function editRowProvince<T extends Row>(row: T, value: unknown, shown?: unknown): T {
  const province = normalizeProvinceName(value);
  if (province ? province === shown : !typedProvince(row)) return row;
  const next: Row = { ...row };
  if (province) next[PROVINCE_OVERRIDE] = province;
  else delete next[PROVINCE_OVERRIDE];
  return next as T;
}

const splitOverrides = (row: Row) => (row[SPLIT_PROVINCE_OVERRIDES] ?? {}) as Record<string, string>;

/**
 * The same for a Bulk Payment transfer. A transfer split by province keeps one
 * typed province per share, so each of its rows is edited on its own.
 */
export function editTransactionProvince<T extends Row>(row: T, value: unknown, shareProvinces?: readonly string[]): T {
  if (!shareProvinces?.length) {
    const next: Row = { ...editRowProvince(row, value) };
    if (!next[PROVINCE_OVERRIDE]) delete next[SPLIT_PROVINCE_OVERRIDES];
    return next as T;
  }
  const province = normalizeProvinceName(value);
  const overrides = { ...splitOverrides(row) };
  for (const automatic of shareProvinces) {
    if (province && province !== automatic) overrides[automatic] = province;
    else delete overrides[automatic];
  }
  const next: Row = { ...row, [SPLIT_PROVINCE_OVERRIDES]: overrides };
  if (!Object.keys(overrides).length) delete next[SPLIT_PROVINCE_OVERRIDES];
  return next as T;
}

/**
 * Province of a Master row: the one typed in its Tỉnh cell, else from its L07, else for MKT Local North rows from
 * the Mã AE (method 2) or the Roster's TÁCH TỈNH (method 1), else from a
 * single-province BU.
 */
export function provinceForRow(row: Row | null | undefined, rosterProvince?: RowProvinceResolver): string {
  if (!row) return "";
  const typed = typedProvince(row);
  if (typed) return typed;
  const own = provinceForL07(rowL07(row));
  if (own) return own;
  const business = provinceForBusiness(rowBusiness(row));
  if (!isMktProvinceRow(row)) return business;
  return provinceForMktRow(row) || business || rosterProvince?.(row) || "";
}

/** The Roster row's own TÁCH TỈNH cell, normalized. Blank when the cell is empty. */
export function rosterRowTachTinh(row: Row): string {
  return normalizeProvinceName(row.tachTinh ?? row["TÁCH TỈNH"] ?? row["Tách tỉnh"]);
}

/** Province of one MKT Roster row: TÁCH TỈNH, else its Charge To Center. */
export function provinceForRosterRow(row: Row): string {
  return rosterRowTachTinh(row) || provinceForL07(rowL07(row)) || provinceForBusiness(rowBusiness(row));
}

/** Display copy with its province; the stored row is never modified. */
export function withProvince<T extends Row>(row: T, rosterProvince?: RowProvinceResolver): T {
  const province = provinceForRow(row, rosterProvince);
  return { ...row, [PROVINCE_COLUMN]: province };
}

/**
 * Place the province column directly after L07, or after the row number when
 * a table has no L07 (Bulk Payment keeps a hidden BU column at its end).
 */
export function insertProvinceColumn(headers: string[]): string[] {
  const isProvince = (header: string) => header.trim().toUpperCase() === PROVINCE_COLUMN.toUpperCase();
  const rest = headers.filter(header => !isProvince(header));
  const anchors = [/^L07$/i, /^(NO\.?|STT|PAYMENT SERIAL NUMBER)$/i];
  for (const anchor of anchors) {
    const index = rest.findIndex(header => anchor.test(header.trim()));
    if (index !== -1) return [...rest.slice(0, index + 1), PROVINCE_COLUMN, ...rest.slice(index + 1)];
  }
  return [PROVINCE_COLUMN, ...rest];
}

const cleanId = (value: unknown) => String(value ?? "").trim().toUpperCase();
const cleanAccount = (value: unknown) => String(value ?? "").replace(/\s/g, "");

/**
 * Bulk Payment rows carry no L07. Resolve each beneficiary's province from the
 * same-person rows in Gross Pay, then Deductions, then the Bank sheet, matching
 * Document ID first and bank account second, as the Bulk Payment BU lookup does.
 */
export function createTransactionProvinceResolver(
  sources: Row[][],
  rosterProvince?: RowProvinceResolver,
): (row: Row) => string {
  const indexes = sources.map((rows) => {
    const byId = new Map<string, Set<string>>();
    const byAccount = new Map<string, Set<string>>();
    const add = (map: Map<string, Set<string>>, key: string, province: string) => {
      if (!key || !province) return;
      const set = map.get(key) ?? new Set<string>();
      set.add(province);
      map.set(key, set);
    };
    for (const row of rows || []) {
      if (!row || row._isTotalRow || row._isSubtotal) continue;
      const province = provinceForRow(row, rosterProvince);
      add(byId, cleanId(row["ID Number"] ?? row["Document ID"] ?? row.CCCD), province);
      add(byAccount, cleanAccount(row["Bank Account Number"] ?? row["Beneficiary Account No."] ?? row["STK AE"]), province);
    }
    return { byId, byAccount };
  });

  return (row: Row) => {
    const own = typedProvince(row) || provinceForL07(rowL07(row));
    if (own) return own;
    const overrides = splitOverrides(row);
    const id = cleanId(row["Document ID"] ?? row["ID Number"]);
    const account = cleanAccount(row["Beneficiary Account No."] ?? row["Bank Account Number"]);
    for (const { byId, byAccount } of indexes) {
      const found = (id ? byId.get(id) : undefined) ?? (account ? byAccount.get(account) : undefined);
      if (found?.size) return joinUnique([...found].map(province => overrides[province] || province));
    }
    return provinceForBusiness(rowBusiness(row));
  };
}

export interface ProvinceShare {
  province: string;
  amount: number;
  /** Provinces of the Gross Pay behind this share, before any typed province. */
  automatic: string[];
}

export const TRANSACTION_AMOUNT_COLUMN = "Payment Amount";

/**
 * A transfer to someone paid at centers in several provinces is split by
 * province, in proportion to their Gross Pay there (same month first). One
 * share means no split. Amounts are whole VND and add up to the transfer.
 */
export function createTransactionProvinceSplitter(
  grossRows: readonly Row[] = [],
  rowProvince: RowProvinceResolver = provinceForRow,
  reportingMonth = "03.2026",
): (row: Row) => ProvinceShare[] {
  type Amounts = Map<string, Map<string, number>>; // month → province → Gross Pay
  const byId = new Map<string, Amounts>();
  const byAccount = new Map<string, Amounts>();
  const add = (index: Map<string, Amounts>, key: string, month: string, province: string, amount: number) => {
    if (!key) return;
    const months = index.get(key) ?? index.set(key, new Map()).get(key)!;
    const provinces = months.get(month) ?? months.set(month, new Map()).get(month)!;
    provinces.set(province, (provinces.get(province) ?? 0) + amount);
  };
  for (const row of grossRows) {
    if (!row || row._isTotalRow || row._isSubtotal) continue;
    const province = rowProvince(row);
    const amount = grossPayRowAmount(row) ?? 0;
    // A province list on one row (several centers in one cell) cannot be split by amount.
    if (!province || province.includes(" / ") || !amount) continue;
    const month = grossPayTableMonth(row, reportingMonth);
    add(byId, cleanId(row["ID Number"] ?? row["Document ID"] ?? row.CCCD), month, province, amount);
    add(byAccount, cleanAccount(row["Bank Account Number"] ?? row["Beneficiary Account No."] ?? row["STK AE"]), month, province, amount);
  }

  const grossByProvince = (row: Row): Map<string, number> | undefined => {
    const id = cleanId(row["Document ID"] ?? row["ID Number"]);
    const account = cleanAccount(row["Beneficiary Account No."] ?? row["Bank Account Number"]);
    const months = (id ? byId.get(id) : undefined) ?? (account ? byAccount.get(account) : undefined);
    if (!months) return undefined;
    const sameMonth = months.get(grossPayTableMonth(row, reportingMonth));
    if (sameMonth) return sameMonth;
    const total = new Map<string, number>();
    for (const provinces of months.values()) {
      for (const [province, amount] of provinces) total.set(province, (total.get(province) ?? 0) + amount);
    }
    return total;
  };

  return (row: Row) => {
    if (typedProvince(row)) return [];
    const payment = parseMoneyToNumber(row[TRANSACTION_AMOUNT_COLUMN]);
    const gross = [...(grossByProvince(row) ?? [])].filter(([, amount]) => amount > 0);
    const grossTotal = gross.reduce((sum, [, amount]) => sum + amount, 0);
    if (gross.length < 2 || !Number.isFinite(payment) || payment <= 0 || grossTotal <= 0) return [];
    const overrides = splitOverrides(row);
    const byProvince = new Map<string, ProvinceShare>();
    for (const [automatic, grossAmount] of gross) {
      const province = overrides[automatic] || automatic;
      const share = byProvince.get(province) ?? { province, amount: 0, automatic: [] };
      share.amount += Math.round(payment * grossAmount / grossTotal);
      share.automatic.push(automatic);
      byProvince.set(province, share);
    }
    const shares = [...byProvince.values()];
    if (shares.length < 2) return [];
    // Rounding difference goes to the largest share so the rows add up to the transfer.
    const largest = shares.reduce((best, share) => (share.amount > best.amount ? share : best), shares[0]);
    largest.amount += Math.round(payment) - shares.reduce((sum, share) => sum + share.amount, 0);
    return shares;
  };
}

/** The part of a province row that says which share of its transfer is edited. */
export const pickProvinceShare = (row: Row): Row => ({
  [PROVINCE_COLUMN]: row[PROVINCE_COLUMN],
  [SPLIT_AUTO_PROVINCES]: row[SPLIT_AUTO_PROVINCES],
});

/**
 * Display rows of a transfer: one per province when it is split, each with
 * its share of the Payment Amount and the transfer's other columns.
 * `_provinceSplitOf` carries `sourceKey` so edits and deletes reach the transfer.
 */
export function splitTransactionRowByProvince<T extends Row>(
  row: T,
  shares: readonly ProvinceShare[],
  sourceKey: string,
): T[] {
  if (shares.length < 2) return [row];
  return shares.map((share, index) => ({
    ...row,
    id: `${sourceKey}::province-${index + 1}`,
    _provinceSplitOf: sourceKey,
    [SPLIT_AUTO_PROVINCES]: share.automatic,
    [PROVINCE_COLUMN]: share.province,
    [TRANSACTION_AMOUNT_COLUMN]: share.amount,
  }));
}
