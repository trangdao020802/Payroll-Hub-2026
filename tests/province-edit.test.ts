import assert from "node:assert/strict";
import test from "node:test";
import type { AppData } from "../src/app/types";
import { createMasterExportDefinition } from "../src/app/lib/utils/master-excel-export";
import { buildPivotFromAppData, editPivotProvince, pivotRowProvince } from "../src/app/lib/utils/pivot-utils";
import { clearMasterPageData } from "../src/app/lib/utils/data-clear-scopes";
import { applyTransactionDraftCellEdit } from "../src/app/lib/utils/transaction-draft";
import {
  PROVINCE_COLUMN,
  TRANSACTION_AMOUNT_COLUMN,
  createTransactionProvinceResolver,
  createTransactionProvinceSplitter,
  editRowProvince,
  provinceForRow,
  splitTransactionRowByProvince,
} from "../src/app/lib/utils/province";

type Row = Record<string, unknown>;
const HIEN = "027307003710";
const gross: Row[] = [
  { "ID Number": HIEN, "Full name": "NGUYEN THI MAI HIEN", L07: "HN0001.PHY", "TOTAL PAYMENT": 149833, "Tháng báo cáo": "03.2026" },
  { "ID Number": HIEN, "Full name": "NGUYEN THI MAI HIEN", L07: "BN0002.TSN", "TOTAL PAYMENT": 945167, "Tháng báo cáo": "03.2026" },
];
const transfer: Row = { id: "tx-1", "Payment Serial Number": 1, "Document ID": HIEN, "Beneficiary Name": "NGUYEN THI MAI HIEN", "Beneficiary Account No.": "3346714831", [TRANSACTION_AMOUNT_COLUMN]: 1095000, "Tháng báo cáo": "03.2026" };

/** What the Bulk Payment table shows for one transfer. */
function shownRows(row: Row, grossRows = gross) {
  const resolve = createTransactionProvinceResolver([grossRows]);
  const split = createTransactionProvinceSplitter(grossRows, provinceForRow, "03.2026");
  return splitTransactionRowByProvince({ ...row, [PROVINCE_COLUMN]: resolve(row) }, split(row), "tx-1#0");
}
const summary = (rows: Row[]) => rows.map(row => [row[PROVINCE_COLUMN], row[TRANSACTION_AMOUNT_COLUMN]]);
/** Type a province in the cell of a shown row, as the table does. */
function type(row: Row, shown: Row, value: string): Row {
  const draft = applyTransactionDraftCellEdit([row], null, { ...row, _provinceSplitAuto: shown._provinceSplitAuto, [PROVINCE_COLUMN]: shown[PROVINCE_COLUMN] }, PROVINCE_COLUMN, value);
  return draft ? draft.rows[0] : row;
}

test("a typed province replaces the one from L07, and clearing the cell brings it back", () => {
  const typed = editRowProvince(gross[0], "hai phong");
  assert.equal(provinceForRow(typed), "HẢI PHÒNG");
  assert.equal(PROVINCE_COLUMN in typed, false);
  assert.equal(provinceForRow(JSON.parse(JSON.stringify(typed))), "HẢI PHÒNG");
  assert.equal(provinceForRow(editRowProvince(typed, "  ")), "HÀ NỘI");
  assert.equal(provinceForRow(editRowProvince(gross[0], "Đà Nẵng")), "ĐÀ NẴNG");
});

test("a typed province also wins for MKT Local North rows and rows without an L07", () => {
  assert.equal(provinceForRow(editRowProvince({ L07: "MKT LOCAL NORTH" }, "BN"), () => "HÀ NỘI"), "BẮC NINH");
  assert.equal(provinceForRow(editRowProvince({}, "Nghệ An")), "NGHỆ AN");
});

test("typing the province that is already automatic stores nothing", () => {
  assert.equal(applyTransactionDraftCellEdit([{ ...transfer, L07: "HN0001.PHY" }], null, { ...transfer, [PROVINCE_COLUMN]: "HÀ NỘI" }, PROVINCE_COLUMN, "Hà Nội"), null);
});

test("a province typed in Gross Pay moves the Bulk Payment share", () => {
  assert.deepEqual(summary(shownRows(transfer, [editRowProvince(gross[0], "Hải Phòng"), gross[1]])), [["HẢI PHÒNG", 149833], ["BẮC NINH", 945167]]);
});

test("each province row of a split transfer is edited on its own", () => {
  const [hanoi] = shownRows(transfer);
  const edited = type(transfer, hanoi, "Hưng Yên");
  assert.deepEqual(summary(shownRows(edited)), [["HƯNG YÊN", 149833], ["BẮC NINH", 945167]]);
  const restored = type(edited, shownRows(edited)[0], "");
  assert.deepEqual(summary(shownRows(restored)), [["HÀ NỘI", 149833], ["BẮC NINH", 945167]]);
});

test("two shares given the same province become one row, and clearing it splits the transfer again", () => {
  const [hanoi] = shownRows(transfer);
  const merged = type(transfer, hanoi, "Bắc Ninh");
  assert.deepEqual(summary(shownRows(merged)), [["BẮC NINH", 1095000]]);
  const moved = type(merged, shownRows(merged)[0], "Hà Nội");
  assert.deepEqual(summary(shownRows(moved)), [["HÀ NỘI", 1095000]]);
  assert.deepEqual(summary(shownRows(type(moved, shownRows(moved)[0], ""))), [["HÀ NỘI", 149833], ["BẮC NINH", 945167]]);
});

test("the Master workbook and the province reconciliation use the typed province", () => {
  const appData = {
    globalMonth: "03.2026",
    Sheet1_AE: { headers: ["L07", "ID Number", "Full name", "TOTAL PAYMENT"], data: [editRowProvince({ ...gross[0], id: "g1", Business: "AHN" }, "Hải Phòng")] },
    Hold_AE: { headers: [], data: [] }, Bank_North_AE: { headers: [], data: [] },
    BankExport: { headers: [], data: [editRowProvince(transfer, "Phú Thọ")] },
    Master_Roster: [], PivotProvinceOverrides: editPivotProvince(undefined, { bu: "AHN", l07: "HN0001.PHY", month: "03.2026" }, "Thanh Hóa"),
  } as unknown as AppData;
  const pages = createMasterExportDefinition(appData).pages;
  const rowsOf = (sheet: string) => pages.flatMap(page => [page, ...(page.children || [])]).find(node => node.sheetName === sheet)!.table!.rows as Row[];
  assert.equal(rowsOf("Gross Pay")[0][PROVINCE_COLUMN], "HẢI PHÒNG");
  const everyProvince = JSON.stringify(pages.flatMap(page => [page, ...(page.children || [])]).map(node => node.table?.rows?.map((row: Row) => row[PROVINCE_COLUMN])));
  assert.match(everyProvince, /PHÚ THỌ/);
  assert.match(everyProvince, /THANH HÓA/);

  const mkt = editRowProvince({ "ID Number": "001", L07: "MKT LOCAL NORTH", Business: "AHN", "TOTAL PAYMENT": 500, "Tháng báo cáo": "03.2026" }, "Hải Phòng");
  assert.equal(buildPivotFromAppData([mkt], [], [], "03.2026").mktProvinceReconciliation["03.2026"].provinces["HẢI PHÒNG"].grossPay, 500);
});

test("a Pivot province is kept per month, BU and L07 and cleared with the Master data", () => {
  const row = { bu: "AHN", l07: "HN0001.PHY", month: "03.2026" };
  const saved = editPivotProvince({}, row, "bac ninh");
  assert.equal(pivotRowProvince(row, saved), "BẮC NINH");
  assert.equal(pivotRowProvince({ ...row, month: "2026-03" }, saved), "BẮC NINH");
  assert.equal(pivotRowProvince({ ...row, month: "04.2026" }, saved), "HÀ NỘI");
  assert.deepEqual(editPivotProvince(saved, row, ""), {});
  const empty = { headers: [], data: [] };
  const cleared = clearMasterPageData({ Sheet1_AE: empty, Hold_AE: empty, Bank_North_AE: empty, SoSanh_AE: empty, BankExport: empty, CustomReport: empty, Final_AE: empty, PivotProvinceOverrides: saved } as unknown as AppData);
  assert.deepEqual(cleared.PivotProvinceOverrides, {});
});
