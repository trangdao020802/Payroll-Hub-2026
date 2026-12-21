import assert from "node:assert/strict";
import test from "node:test";
import type { AppData } from "../src/app/types";
import { createMasterExportDefinition } from "../src/app/lib/utils/master-excel-export";
import { masterTableExportColumns } from "../src/app/lib/utils/master-table-columns";
import { BANK_TRANSACTION_EXPORT_HEADERS } from "../src/app/lib/utils/excel-export";
import {
  PROVINCE_BY_L07,
  PROVINCE_COLUMN,
  createTransactionProvinceResolver,
  insertProvinceColumn,
  provinceForL07,
  provinceForRow,
  withProvince,
} from "../src/app/lib/utils/province";

const BULK_PAYMENT_CENTERS = `AA	AA
BN0001.LTT	BẮC NINH
BN0002.TSN	BẮC NINH
CAMBRIDGE	CAMBRIDGE
CONTEST	CONTEST
HN0001.PHY	HÀ NỘI
HN0002.THA	HÀ NỘI
HN0003.HQV	HÀ NỘI
HN0004.LGI	HÀ NỘI
HN0005.NVL	HÀ NỘI
HN0007.VQN	HÀ NỘI
HN0010.MDH	HÀ NỘI
HN0012.NHT	HÀ NỘI
HN0014.TMI	HÀ NỘI
HN0015.VPU	HÀ NỘI
HN0016.PDP	HÀ NỘI
HN0017.HNI	HÀ NỘI
HN0018.VTP	HÀ NỘI
HN0019.NTN	HÀ NỘI
HN0021.NGD	HÀ NỘI
HN0022.NVO	HÀ NỘI
HN0023.LDM	HÀ NỘI
HN0024.TCY	HÀ NỘI
HN0025.LTT	HÀ NỘI
HN0026.VHG	HÀ NỘI
HN0027.OPK	HÀ NỘI
HN0028.PVD	HÀ NỘI
HN0029.VPH	HÀ NỘI
HN0030.AKH	HÀ NỘI
HN0031.AHG	HÀ NỘI
HN0032.LLQ	HÀ NỘI
HN0033.DAH	HÀ NỘI
HN0034.HTN	HÀ NỘI
HN0200.ASP	HÀ NỘI
HY0001.ECP	HƯNG YÊN
QN0001.HLG	QUẢNG NINH
VIN001.CTG	NGHỆ AN
VP0001.PCT	VĨNH PHÚC
HP0001.LHP	HẢI PHÒNG
HP0002.HBT	HẢI PHÒNG
HP0003.VIN	HẢI PHÒNG
Hai Phong	HẢI PHÒNG
PT0001.HVG	PHÚ THỌ
TH0001.TPU	THANH HÓA
TN0001.LNQ	THÁI NGUYÊN`.split("\n").map(line => line.split("\t") as [string, string]);

test("every Bulk Payment center resolves to its business province", () => {
  assert.equal(Object.keys(PROVINCE_BY_L07).length, BULK_PAYMENT_CENTERS.length);
  for (const [l07, province] of BULK_PAYMENT_CENTERS) {
    assert.equal(provinceForL07(l07), province, l07);
  }
});

test("province lookup accepts center aliases but keeps Cambridge and Contest separate", () => {
  assert.equal(provinceForL07(" hn0007.vqn "), "HÀ NỘI");
  assert.equal(provinceForL07("HP1.LHP"), "HẢI PHÒNG");
  assert.equal(provinceForL07("HAI PHONG"), "HẢI PHÒNG");
  assert.equal(provinceForL07("VIN01.CT"), "NGHỆ AN");
  assert.equal(provinceForL07("CAMBRIDGE"), "CAMBRIDGE");
  assert.equal(provinceForL07("CONTEST"), "CONTEST");
  assert.equal(provinceForL07("HN0001.PHY, BN0001.LTT"), "HÀ NỘI / BẮC NINH");
  for (const unknown of ["", "UNKNOWN", "MKT LOCAL NORTH", "ZHN0000.GY", null, undefined]) {
    assert.equal(provinceForL07(unknown), "");
  }
});

test("a row without a listed L07 falls back only to single-province business units", () => {
  assert.equal(provinceForRow({ L07: "MKT LOCAL NORTH_HP", Business: "AHP" }), "HẢI PHÒNG");
  assert.equal(provinceForRow({ L07: "", BU: "ATN" }), "THÁI NGUYÊN");
  assert.equal(provinceForRow({ L07: "", BU: "AHN" }), "");
  assert.equal(provinceForRow({ L07: "CAMBRIDGE", Business: "AHP" }), "CAMBRIDGE");
});

test("the province column is display-only and sits right after L07", () => {
  const source = { L07: "TH0001.TPU", "TOTAL PAYMENT": 10 };
  const display = withProvince(source);
  assert.equal(display[PROVINCE_COLUMN], "THANH HÓA");
  assert.equal(PROVINCE_COLUMN in source, false);
  assert.deepEqual(insertProvinceColumn(["No.", "BU", "L07", PROVINCE_COLUMN, "ID Number"]),
    ["No.", "BU", "L07", PROVINCE_COLUMN, "ID Number"]);
  assert.deepEqual(insertProvinceColumn(["Payment Serial Number", "Beneficiary Name", "BU", PROVINCE_COLUMN]),
    ["Payment Serial Number", PROVINCE_COLUMN, "Beneficiary Name", "BU"]);
  assert.deepEqual(
    masterTableExportColumns({ headers: ["BU", "L07", "ID Number"], data: [] }, "Sheet1_AE").map(column => column.key).slice(0, 5),
    ["No.", "BU", "L07", PROVINCE_COLUMN, "ID Number"],
  );
});

test("Bulk Payment beneficiaries take the province of their Gross Pay, then Deductions, then Bank rows", () => {
  const resolve = createTransactionProvinceResolver([
    [{ "ID Number": "001", L07: "HN0007.VQN" }, { "ID Number": "002", L07: "TH0001.TPU" }, { "ID Number": "002", L07: "HP0001.LHP" }],
    [{ "ID Number": "003", L07: "QN0001.HLG" }],
    [{ "Bank Account Number": "999 888", L07: "VP0001.PCT" }],
  ]);
  assert.equal(resolve({ "Document ID": "001" }), "HÀ NỘI");
  assert.equal(resolve({ "Document ID": "002" }), "THANH HÓA / HẢI PHÒNG");
  assert.equal(resolve({ "Document ID": "003" }), "QUẢNG NINH");
  assert.equal(resolve({ "Beneficiary Account No.": "999888" }), "VĨNH PHÚC");
  assert.equal(resolve({ "Document ID": "404", BU: "APT" }), "PHÚ THỌ");
  assert.equal(resolve({ "Document ID": "404", BU: "AHN" }), "");
});

test("the Master workbook adds Tỉnh to Gross Pay, Deductions, Transaction and Pivot without saving it", () => {
  const appData = {
    globalMonth: "02.2026",
    Sheet1_AE: {
      headers: ["Tháng báo cáo", "BU", "L07", "ID Number", "Full name", "TOTAL PAYMENT"],
      data: [{ "Tháng báo cáo": "02.2026", BU: "AHN", L07: "BN0001.LTT", "ID Number": "001",
        "Full name": "EMPLOYEE ONE", "TOTAL PAYMENT": 1000, "CHARGE TO LXO": 1000 }],
    },
    Hold_AE: {
      headers: ["Tháng báo cáo", "BU", "L07", "ID Number", "Full name", "TOTAL PAYMENT"],
      data: [{ "Tháng báo cáo": "02.2026", BU: "AHN", L07: "BN0001.LTT", "ID Number": "001",
        "Full name": "EMPLOYEE ONE", "TOTAL PAYMENT": -200, "Nghiệp vụ": "HOLD" }],
    },
    BankExport: {
      headers: [...BANK_TRANSACTION_EXPORT_HEADERS],
      data: [{ "Payment Serial Number": 1, "Beneficiary Account No.": "001122", "Beneficiary Name": "EMPLOYEE ONE",
        "Document ID": "001", "Payment Amount": 800, "Transaction Currency": "VND" }],
    },
    Bank_North_AE: { headers: [], data: [] },
    Master_Roster: [],
  } as unknown as AppData;

  const definition = createMasterExportDefinition(appData);
  const tables = new Map(definition.pages.flatMap(page => page.children || [])
    .filter(node => node.table).map(node => [node.sheetName, node.table!]));
  for (const sheet of ["Gross Pay", "Deductions", "Transaction", "Pivot Master"]) {
    assert.equal(tables.get(sheet)?.rows[0]?.[PROVINCE_COLUMN], "BẮC NINH", sheet);
  }
  for (const sheet of ["Gross Pay", "Deductions", "Transaction"]) {
    assert.ok(tables.get(sheet)?.columns?.some(column => column.key === PROVINCE_COLUMN), sheet);
  }
  assert.equal(PROVINCE_COLUMN in appData.Sheet1_AE.data[0], false);
  assert.equal(PROVINCE_COLUMN in appData.Hold_AE.data[0], false);
  assert.equal(PROVINCE_COLUMN in appData.BankExport.data[0], false);
});
