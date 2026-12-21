/* eslint-disable @typescript-eslint/no-explicit-any */
import { PROVINCE_COLUMN } from "./province";
import { withCanonicalTransactionDocumentId } from "./transaction-history";

type Row = Record<string, any>;

const rowId = (row: Row) => String(row["ID Number"] || row["CCCD"] || row["Document ID"] || "").trim();
const rowAccount = (row: Row) => String(row["Bank Account Number"] || row["Beneficiary Account No."] || "").trim();

/** BU of a transfer that has none: the beneficiary's Gross Pay, then Deductions, then the payment text. */
function inferTransactionBusiness(row: Row, canonical: Row, grossRows: readonly Row[], holdRows: readonly Row[]): string {
  let bu = String(row["_fileBank"] || row["Business"] || row["BU"] || "").trim();
  if (!bu) {
    const docId = String(canonical["Document ID"] || canonical["ID Number"] || "").trim();
    const accNo = String(canonical["Beneficiary Account No."] || canonical["Bank Account Number"] || "").trim();
    if (docId || accNo) {
      const sameBeneficiary = (source: Row) =>
        (docId && rowId(source) === docId) || (accNo && rowAccount(source) === accNo);
      const matched = grossRows.find(sameBeneficiary) ?? holdRows.find(sameBeneficiary);
      if (matched) bu = matched.Business || matched.BU || "";
    }
  }
  if (!bu) {
    const det = String(row["Payment details"] || row["Beneficiary Name"] || "").toUpperCase();
    if (det.includes("AHP") || det.includes("HAI PHONG") || det.includes("HAIPHONG")) bu = "AHP";
    else if (det.includes("ATH") || det.includes("THANH HOA")) bu = "ATH";
    else if (det.includes("ATN") || det.includes("THAI NGUYEN")) bu = "ATN";
    else if (det.includes("APT") || det.includes("PHU THO")) bu = "APT";
    else bu = "AHN";
  }
  return bu === "AHN_HP" ? "AHP" : bu;
}

/**
 * Batch Payment rows as the table shows them: canonical Document ID, a BU
 * when the row has none, and the display-only Tỉnh. Nothing here is saved.
 */
export function withTransactionDisplayFields(
  rows: readonly Row[],
  { grossRows = [], holdRows = [], resolveProvince }: {
    grossRows?: readonly Row[];
    holdRows?: readonly Row[];
    resolveProvince: (row: Row) => string;
  },
): Row[] {
  return rows.map((row) => {
    const canonical: Row = { ...withCanonicalTransactionDocumentId(row) };
    if (!canonical.BU && !canonical.Business) {
      canonical.BU = inferTransactionBusiness(row, canonical, grossRows, holdRows);
    }
    canonical[PROVINCE_COLUMN] = resolveProvince(canonical);
    return canonical;
  });
}
