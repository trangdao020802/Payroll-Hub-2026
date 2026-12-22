import assert from "node:assert/strict";
import test, { type TestContext } from "node:test";
import * as XLSX from "xlsx";
import { INITIAL_APP_DATA } from "../src/app/constants/initial-data";
import type { AppData } from "../src/app/types";
import { parseMasterWorkbook } from "../src/app/workers/masterImport.worker";
import { processMasterAEData, type MasterAEProcessingContext } from "../src/app/lib/utils/master-ae-processing";
import { calculateReconciliationTotals } from "../src/app/lib/utils/reconciliation-sync";
import { createDeductionsRowProjector } from "../src/app/lib/utils/deductions-view";
import { parseMoneyToNumber } from "../src/app/lib/utils/data-utils";

const SHEET_1 = ["No.", "ID Number", "Full name", "Salary Scale", "From", "To", "Bank Account Number", "Contract No", "CHARGE TO LXO", "CHARGE TO EC", "TOTAL PAYMENT", "Center"];
const BANK = ["No", "ID Number", "Full name", "Bank Account Number", "TOTAL PAYMENT", "Payment details"];
const DEDUCTIONS = ["No.", "ID Number", "Full name", "Bank Account Number", "TOTAL PAYMENT", "CENTER NOTE", "NOTE"];

function book(name: string, sheets: Record<string, unknown[][]>) {
  const workbook = XLSX.utils.book_new();
  for (const [sheetName, rows] of Object.entries(sheets)) {
    XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(rows), sheetName);
  }
  return new File([XLSX.write(workbook, { type: "array", bookType: "xlsx" })], name);
}

function setup(t: TestContext, files: File[], globalMonth = "12.2026") {
  const storage = new Map<string, string>();
  const fakes = {
    window: new EventTarget(),
    localStorage: { getItem: (key: string) => storage.get(key) ?? null, setItem: (key: string, value: string) => storage.set(key, value) },
  };
  for (const [key, value] of Object.entries(fakes)) {
    const previous = Object.getOwnPropertyDescriptor(globalThis, key);
    Object.defineProperty(globalThis, key, { configurable: true, value });
    t.after(() => previous ? Object.defineProperty(globalThis, key, previous) : Reflect.deleteProperty(globalThis, key));
  }
  let data: AppData = structuredClone(INITIAL_APP_DATA);
  data.globalMonth = globalMonth;
  data.Ae_Global_Inputs = files.map((file, index) => ({
    id: `file-${index}`, name: file.name, fileObj: file, status: "ready", bank: "NORTH", month: globalMonth,
  }));
  const context = {
    appData: data,
    updateAppData: (update: (previous: AppData) => AppData) => { data = update(data); context.appData = data; },
    preparedMasterFiles: new Map(), parseMasterFileInWorker: parseMasterWorkbook, masterAeFields: [],
    setIsProcessing() {}, setProgress() {}, setProcessingMessage() {}, onComplete() {},
  } as unknown as MasterAEProcessingContext;
  return { run: () => processMasterAEData(context), data: () => data };
}

const total = (rows: Record<string, unknown>[]) => rows.reduce((sum, row) => sum + parseMoneyToNumber(row["TOTAL PAYMENT"]), 0);

const twoContracts = [SHEET_1,
  [1, "001099000001", "Nguyen Van An", "S1", "01/12/2026", "10/12/2026", "0011111111", "HD-1", 100000, 0, 100000, "Ham Nghi"],
  [2, "001099000001", "Nguyen Van An", "S1", "11/12/2026", "20/12/2026", "0011111111", "HD-2", 0, 100000, 100000, "Ham Nghi"]];

test("two contracts with the same amount are both paid", async (t) => {
  const app = setup(t, [book("NORTH 12.2026.xlsx", {
    "Sheet 1": twoContracts,
    BANK: [BANK, [1, "001099000001", "Nguyen Van An", "0011111111", 100000, "x"], [2, "001099000001", "Nguyen Van An", "0011111111", 100000, "y"]],
  })]);
  await app.run();
  assert.equal(app.data().Sheet1_AE.data.length, 2);
  assert.equal(total(app.data().Sheet1_AE.data), 200000);
  assert.equal(total(app.data().Bank_North_AE.data), 200000);

  // Running the same file again replaces its rows instead of adding to them.
  await app.run();
  assert.equal(total(app.data().Sheet1_AE.data), 200000);
  assert.equal(total(app.data().Bank_North_AE.data), 200000);
});

test("the same rows in a second file are still counted once", async (t) => {
  const app = setup(t, [
    book("NORTH 12.2026.xlsx", { "Sheet 1": twoContracts }),
    book("NORTH 12.2026 copy.xlsx", { "Sheet 1": twoContracts }),
  ]);
  await app.run();
  assert.equal(app.data().Sheet1_AE.data.length, 2);
  assert.equal(total(app.data().Sheet1_AE.data), 200000);
});

test("an old HOLD is not deducted again, before or after the Deductions view adds its month", async (t) => {
  const app = setup(t, [book("NORTH 12.2026.xlsx", {
    "Sheet 1": [SHEET_1,
      [1, "001099000001", "Nguyen Van An", "S1", "", "", "0011111111", "HD-1", 100000, 0, 100000, "Ham Nghi"],
      [2, "001099000002", "Tran Thi Binh", "S1", "", "", "0022222222", "HD-3", 300000, 0, 300000, "Ham Nghi"]],
    BANK: [BANK, [1, "001099000001", "Nguyen Van An", "0011111111", 100000, "x"]],
    "Hold T12": [DEDUCTIONS, [1, "001099000002", "Tran Thi Binh", "0022222222", 300000, "Ham Nghi", ""]],
    "Hold T11": [DEDUCTIONS, [1, "001099000003", "Le Van Cuong", "0033333333", 500000, "Ham Nghi", ""]],
    "Add T10": [DEDUCTIONS, [1, "001099000004", "Pham Thi Dung", "0044444444", 70000, "Ham Nghi", ""]],
  })]);
  await app.run();
  const raw = app.data();
  // 400.000 Gross Pay - 300.000 HOLD of T12 + 70.000 ADD; HOLD of T11 was deducted in T11.
  assert.equal(calculateReconciliationTotals(raw, "12.2026").expected, 170000);

  const view = createDeductionsRowProjector("12.2026")(raw.Hold_AE.data);
  assert.equal(calculateReconciliationTotals({ ...raw, Hold_AE: { ...raw.Hold_AE, data: view } }, "12.2026").expected, 170000);
  const months = Object.fromEntries(view.map((row) => [String(row["Full name"]).toUpperCase(), row["Tháng phát sinh"]]));
  assert.match(String(months["TRAN THI BINH"]), /12.*2026/);
  assert.match(String(months["LE VAN CUONG"]), /11.*2026/);
  assert.match(String(months["PHAM THI DUNG"]), /10.*2026/);
});
