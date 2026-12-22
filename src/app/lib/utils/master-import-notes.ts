import { parseMoneyToNumber, removeVietnameseTones } from "./data-utils";

type ImportNote = "missingId" | "missingAccount" | "duplicateGross" | "duplicateBank";

const NOTE_TEXT: Record<ImportNote, string> = {
  missingId: "dòng Sheet 1 thiếu ID Number, không đưa vào Gross Pay",
  missingAccount: "dòng BANK thiếu số tài khoản, không đưa vào Bank",
  duplicateGross: "dòng Sheet 1 trùng giữa các sheet hoặc file, chỉ tính một lần",
  duplicateBank: "dòng BANK trùng giữa các sheet hoặc file, chỉ tính một lần",
};

// "Tổng", "Tổng cộng", "TOTAL PAYMENT", but not a person named Tống Thị Hà.
const TOTAL_LINE = /^((GRAND\s+|SUB\s*)?TOTAL\b.*|TONG(\s+(CONG|SO)\b.*)?|CONG)\s*:?$/i;

/**
 * Collects payment rows an import leaves out, so the user sees how many and
 * how much instead of finding the difference later. Total lines and rows
 * without a person or an amount are not payments and are not reported.
 */
export function createImportNotes() {
  const notes = new Map<ImportNote, { count: number; amount: number }>();
  return {
    add(note: ImportNote, row: Record<string, unknown>) {
      const name = removeVietnameseTones(String(row["Full name"] || "")).trim();
      const amount = parseMoneyToNumber(row["TOTAL PAYMENT"] || 0);
      if (!name || !amount || TOTAL_LINE.test(name)) return;
      const entry = notes.get(note) || { count: 0, amount: 0 };
      notes.set(note, { count: entry.count + 1, amount: entry.amount + amount });
    },
    messages(): string[] {
      return (Object.keys(NOTE_TEXT) as ImportNote[]).flatMap((note) => {
        const entry = notes.get(note);
        return entry ? [`${entry.count} ${NOTE_TEXT[note]} (${Math.round(entry.amount).toLocaleString("vi-VN")}đ)`] : [];
      });
    },
  };
}
