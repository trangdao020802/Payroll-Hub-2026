import type { AppData } from "../../types";
import { commitTransactionEdits } from "./transaction-activity";
import { cacheActiveTransactionMonth } from "./reconciliation-sync";
import type { TransactionRow } from "./transaction-history";
import { editTransactionField, protectSavedTransactionIdentity } from './transaction-saved-fields';
import { BANK_TRANSACTION_EXPORT_HEADERS } from "./excel-export";
import { PROVINCE_COLUMN, SPLIT_AUTO_PROVINCES, editTransactionProvince, normalizeProvinceName } from "./province";

export interface TransactionDraft {
  sourceRows: TransactionRow[];
  rows: TransactionRow[];
  editCount: number;
}

function matchesTransactionRow(
  candidate: TransactionRow,
  target: TransactionRow,
): boolean {
  if (candidate === target) return true;

  const candidateId = candidate.id;
  const targetId = target.id;
  if (candidateId && targetId && candidateId === targetId) return true;

  const candidateSerial = candidate["Payment Serial Number"];
  const targetSerial = target["Payment Serial Number"];
  return Boolean(
    candidateSerial && targetSerial && candidateSerial === targetSerial,
  );
}

const BENEFICIARY_FIELDS = ["Beneficiary Name", "Beneficiary Account No.", "Document ID"];

function editedTransactionRow(row: TransactionRow, targetRow: TransactionRow, field: string, value: unknown): TransactionRow | null {
  if (field === PROVINCE_COLUMN) {
    if (normalizeProvinceName(value) === String(targetRow[PROVINCE_COLUMN] ?? "")) return null;
    const edited = editTransactionProvince(row, value, targetRow[SPLIT_AUTO_PROVINCES] as string[] | undefined);
    return JSON.stringify(edited) === JSON.stringify(row) ? null : edited;
  }
  if (String(row[field] ?? "") === String(value ?? "")) return null;
  const edited = editTransactionField(row, field, value);
  // A new row is a normal transfer once it says who is paid.
  if (edited._isNew && BENEFICIARY_FIELDS.some(key => String(edited[key] ?? "").trim())) delete edited._isNew;
  return edited;
}

/** A transfer added by hand, with the same fixed columns as a generated one. */
export function createBlankTransactionRow(reportMonth: string, id: string): TransactionRow {
  return {
    id,
    _isNew: true,
    ...Object.fromEntries(BANK_TRANSACTION_EXPORT_HEADERS.map(header => [header, ""])),
    "Tháng báo cáo": reportMonth,
    "Transaction Type Code": "BT",
    "Transaction Currency": "VND",
    "Charge Type": "OUR",
    "Payment Amount": 0,
  };
}

/** Insert a transfer under another one (at the end without one) and renumber the list. */
export function insertTransactionRow(rows: TransactionRow[], above: TransactionRow | undefined, added: TransactionRow): TransactionRow[] {
  const index = above ? rows.findIndex(row => matchesTransactionRow(row, above)) : -1;
  const next = [...rows];
  next.splice(index >= 0 ? index + 1 : rows.length, 0, added);
  return next.map((row, position) => ({ ...row, "Payment Serial Number": position + 1 }));
}

export function applyTransactionDraftCellEdit(
  savedRows: TransactionRow[],
  currentDraft: TransactionDraft | null,
  targetRow: TransactionRow,
  field: string,
  value: unknown,
): TransactionDraft | null {
  const activeDraft =
    currentDraft?.sourceRows === savedRows ? currentDraft : null;
  const workingRows = activeDraft?.rows || savedRows;
  const rowIndex = workingRows.findIndex((row) =>
    matchesTransactionRow(row, targetRow),
  );
  if (rowIndex === -1) return activeDraft;
  const edited = editedTransactionRow(workingRows[rowIndex], targetRow, field, value);
  if (!edited) return activeDraft;

  const rows = [...workingRows];
  rows[rowIndex] = edited;
  return {
    sourceRows: savedRows,
    rows,
    editCount: (activeDraft?.editCount || 0) + 1,
  };
}

export function saveTransactionDraft(
  appData: AppData,
  draft: TransactionDraft,
  savedAt = new Date().toISOString(),
): AppData | null {
  if (appData.BankExport.data !== draft.sourceRows) return null;

  return cacheActiveTransactionMonth({
    ...appData,
    BankExport: { ...appData.BankExport, data: draft.rows.map((row, index) =>
      row === draft.sourceRows[index] ? row : protectSavedTransactionIdentity(row)) },
    TransactionActivity: commitTransactionEdits(
      appData,
      savedAt,
      draft.editCount,
    ),
  });
}
