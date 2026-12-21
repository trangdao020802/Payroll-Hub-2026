import assert from "node:assert/strict";
import test from "node:test";
import type { AppData } from "../src/app/types";
import {
  TRANSACTION_MONTH_COLUMN,
  paidTransactionMonths,
  transactionPeriodLabel,
  withTransactionMonth,
} from "../src/app/lib/utils/transaction-all-months";
import { withTransactionDisplayFields } from "../src/app/lib/utils/transaction-display";
import { PROVINCE_COLUMN } from "../src/app/lib/utils/province";

type Cache = NonNullable<AppData["TransactionMonthCache"]>;
const table = (data: Record<string, unknown>[]) => ({ headers: [], data }) as unknown as Cache["months"][string]["table"];
const pay = (name: string, amount: number, extra: Record<string, unknown> = {}) => ({
  "Beneficiary Name": name,
  "Payment Amount": amount,
  ...extra,
});

test("paid months list every month with payments, newest first, the selected month live", () => {
  const cache: Cache = {
    activePeriod: "2026-03",
    months: {
      "2026-01": { table: table([pay("A", 100), pay("B", 200), { _isTotalRow: true, "Payment Amount": 300 }]) },
      "2026-02": { table: table([]) },
      "2026-03": { table: table([pay("OLD", 1)]) },
    },
    cloudMonths: {
      "2026-01": { id: "9", period: "2026-01-01", created_at: "", rows: [pay("CLOUD", 999)] },
      "2025-12": { id: "8", period: "2025-12-01", created_at: "", rows: [pay("C", "1.500.000")] },
      "2026-02": { id: "7", period: "2026-02-01", created_at: "", rows: [pay("D", 50)] },
    },
  };

  const months = paidTransactionMonths(cache, "2026-03", [pay("LIVE", 400)]);

  assert.deepEqual(months.map((month) => month.label), ["03.2026", "01.2026", "12.2025"]);
  // The month on screen shows its current rows, not the cached copy.
  assert.deepEqual(months[0].rows.map((row) => row["Beneficiary Name"]), ["LIVE"]);
  // A working copy on this device wins over the store; total rows are not payments.
  assert.deepEqual(months[1].rows.map((row) => row["Beneficiary Name"]), ["A", "B"]);
  assert.equal(months[1].total, 300);
  // Only in the store: still listed.
  assert.equal(months[2].total, 1_500_000);
  // A month emptied on this device is not listed, even if the store has an older version.
  assert.equal(months.some((month) => month.period === "2026-02"), false);
});

test("paid months skip an empty selected month and unreadable keys", () => {
  const cache = {
    activePeriod: "2026-04",
    months: { "not-a-month": { table: table([pay("X", 1)]) } },
    cloudMonths: { "2026-03": { id: "1", period: "2026-03-01", created_at: "", rows: [pay("A", 10)] } },
  } as unknown as Cache;

  const months = paidTransactionMonths(cache, "04.2026", []);

  assert.deepEqual(months.map((month) => month.period), ["2026-03"]);
  assert.deepEqual(paidTransactionMonths(undefined, "", []), []);
  assert.equal(transactionPeriodLabel("2026-03"), "03.2026");
});

test("all-months rows carry their month and ids that cannot collide across months", () => {
  const march = withTransactionMonth([{ id: 1, "Payment Amount": 10 }, { "Payment Amount": 20 }], { period: "2026-03", label: "03.2026" });
  const april = withTransactionMonth([{ id: 1, "Payment Amount": 30 }], { period: "2026-04", label: "04.2026" });

  assert.deepEqual(march.map((row) => row[TRANSACTION_MONTH_COLUMN]), ["03.2026", "03.2026"]);
  const ids = [...march, ...april].map((row) => row.id);
  assert.equal(new Set(ids).size, ids.length);
});

test("display fields fill BU from Gross Pay, then Deductions, then the payment text, and set Tỉnh", () => {
  const grossRows = [{ "ID Number": "111", Business: "ATH" }];
  const holdRows = [{ "Bank Account Number": "222", Business: "ATN" }];
  const rows = withTransactionDisplayFields(
    [
      pay("FROM GROSS", 1, { "Document ID": "111" }),
      pay("FROM HOLD", 1, { "Beneficiary Account No.": "222" }),
      pay("FROM TEXT", 1, { "Payment details": "LUONG HAI PHONG" }),
      pay("DEFAULT", 1),
      pay("KEEPS BU", 1, { BU: "APT" }),
    ],
    { grossRows, holdRows, resolveProvince: (row) => `P-${row.BU}` },
  );

  assert.deepEqual(rows.map((row) => row.BU), ["ATH", "ATN", "AHP", "AHN", "APT"]);
  assert.deepEqual(rows.map((row) => row[PROVINCE_COLUMN]), ["P-ATH", "P-ATN", "P-AHP", "P-AHN", "P-APT"]);
});
