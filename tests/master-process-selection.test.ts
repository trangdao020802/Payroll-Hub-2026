import assert from "node:assert/strict";
import test, { type TestContext } from "node:test";
import * as XLSX from "xlsx";
import { INITIAL_APP_DATA } from "../src/app/constants/initial-data";
import { processMasterAEData, type AERow, type MasterAEProcessingContext } from "../src/app/lib/utils/master-ae-processing";
import {
  defaultMasterProcessSelection,
  masterInputState,
  needsMasterProcessChoice,
  processableMasterInputs,
} from "../src/app/lib/utils/master-process-selection";
import { parseMasterWorkbook } from "../src/app/workers/masterImport.worker";
import type { AppData } from "../src/app/types";

const file = (name: string, rows: (string | number)[][]) => {
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet([["ID Number", "Full name", "Center", "TOTAL PAYMENT"], ...rows]), "Sheet 1");
  return new File([XLSX.write(workbook, { bookType: "xlsx", type: "array" })], name);
};
const input = (id: string, status: string, fileObj?: File): AERow =>
  ({ id, name: fileObj?.name || id, status, fileObj, bank: "NORTH", month: "08.2026" });

test("only files not processed successfully are ticked by default", () => {
  const blank = new File([], "x.xlsx");
  const inputs = [
    input("new", "ready", blank),
    input("uploaded", "Uploaded", blank),
    input("done", "Success", blank),
    input("failed", "Error: Invalid format", blank),
    input("no-file", "ready"),
  ];

  assert.deepEqual(inputs.map(masterInputState), ["new", "new", "processed", "error", "new"]);
  assert.deepEqual(processableMasterInputs(inputs).map((row) => row.id), ["new", "uploaded", "done", "failed"]);
  assert.deepEqual([...defaultMasterProcessSelection(inputs)], ["new", "uploaded", "failed"]);
  assert.equal(needsMasterProcessChoice(inputs), true);
  // Nothing processed yet: no question, everything runs as before.
  assert.equal(needsMasterProcessChoice(inputs.filter((row) => row.id !== "done")), false);
});

function harness(t: TestContext, data: AppData) {
  const storage = new Map<string, string>();
  const descriptors = new Map(["window", "localStorage"].map((key) => [key, Object.getOwnPropertyDescriptor(globalThis, key)]));
  Object.defineProperty(globalThis, "window", { configurable: true, value: new EventTarget() });
  Object.defineProperty(globalThis, "localStorage", {
    configurable: true,
    value: { getItem: (key: string) => storage.get(key) ?? null, setItem: (key: string, value: string) => storage.set(key, value) },
  });
  t.after(() => {
    for (const [key, descriptor] of descriptors) {
      if (descriptor) Object.defineProperty(globalThis, key, descriptor);
      else Reflect.deleteProperty(globalThis, key);
    }
  });
  let current = data;
  const context: MasterAEProcessingContext = {
    appData: data,
    updateAppData: (updater) => { current = updater(current); },
    preparedMasterFiles: new Map(),
    parseMasterFileInWorker: parseMasterWorkbook,
    masterAeFields: [],
    setIsProcessing: () => {},
    setProgress: () => {},
    setProcessingMessage: () => {},
    onComplete: () => {},
  };
  return { context, data: () => current };
}

function editedEarlierImport() {
  const older = file("NORTH A 08.2026.xlsx", [["000000000001", "Nguyen Van An", "Ocean Park", 120000]]);
  const newer = file("NORTH B 08.2026.xlsx", [["000000000002", "Nguyen Van Bao", "Ocean Park", 200000]]);
  const data = structuredClone(INITIAL_APP_DATA);
  data.globalMonth = "08.2026";
  data.Ae_Global_Inputs = [input("a", "Success", older), input("b", "ready", newer)];
  // File A was processed earlier and its amount was then corrected by hand.
  data.Sheet1_AE = { ...data.Sheet1_AE, data: [{
    "ID Number": "000000000001", "Full name": "Nguyen Van An", L07: "HN0027.OPK", Business: "AHN",
    "TOTAL PAYMENT": 150000, "Tháng báo cáo": "08.2026", _fileMonth: "08.2026", _masterInputId: "a", "TÊN FILE": older.name,
  }] };
  return data;
}

test("processing every file again replaces the corrected rows of the earlier file", async (t) => {
  const run = harness(t, editedEarlierImport());
  await processMasterAEData(run.context);
  const gross = run.data().Sheet1_AE.data.map((row) => [row["ID Number"], row["TOTAL PAYMENT"]]);
  assert.deepEqual(gross, [["000000000001", 120000], ["000000000002", 200000]]);
});

test("processing only the new file keeps the edited rows of a file processed before", async (t) => {
  const data = editedEarlierImport();
  const run = harness(t, data);

  const targets = data.Ae_Global_Inputs.filter((row) => defaultMasterProcessSelection(data.Ae_Global_Inputs).has(row.id));
  await processMasterAEData(run.context, targets);

  const gross = run.data().Sheet1_AE.data.map((row) => [row["ID Number"], row["TOTAL PAYMENT"]]);
  assert.deepEqual(gross, [["000000000001", 150000], ["000000000002", 200000]]);
  assert.deepEqual(run.data().Ae_Global_Inputs.map((row) => row.status), ["Success", "Success"]);
});
