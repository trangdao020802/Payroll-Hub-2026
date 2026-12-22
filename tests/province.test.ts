import assert from "node:assert/strict";
import test from "node:test";
import type { AppData } from "../src/app/types";
import { createMasterExportDefinition } from "../src/app/lib/utils/master-excel-export";
import { masterTableExportColumns } from "../src/app/lib/utils/master-table-columns";
import { BANK_TRANSACTION_EXPORT_HEADERS } from "../src/app/lib/utils/excel-export";
import { readMasterMktRosterSheet } from "../src/app/lib/utils/master-mkt-roster";
import {
  buildPivotFromAppData,
  createMktRosterProvinceResolver,
  extractPivotMktTypeData,
  refreshPivotRosterCache,
} from "../src/app/lib/utils/pivot-utils";
import {
  PROVINCE_BY_L07,
  PROVINCE_COLUMN,
  TRANSACTION_AMOUNT_COLUMN,
  createTransactionProvinceResolver,
  createTransactionProvinceSplitter,
  splitTransactionRowByProvince,
  insertProvinceColumn,
  normalizeProvinceName,
  provinceForL07,
  provinceForMktAe,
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

const MKT_MONTH = "10.2026";
// MKT Local North roster sheet: the TÁCH TỈNH header is matched without case or diacritics.
const mktRoster = () => readMasterMktRosterSheet([
  ["ID Number", "Full name", "Charge to Center MKT", "Type", "Duration", "Amount", " tách_Tỉnh "],
  ["1", "Employee One", "HN0001.PHY", "LPAR", "02:00", 300000, "ha noi"],
  ["1", "Employee One", "BN0001.LTT", "LPAR", "01:00", 100000, "Bắc Ninh"],
  ["2", "Employee Two", "HN0001.PHY", "LDEM", "01:00", 50000, "Thanh Hoá"],
  ["3", "Employee Three", "HY0001.ECP", "LDEM", "01:00", 70000, ""],
], MKT_MONTH, "MKT LOCAL NORTH T10.2026.xlsx")!;

const mktGross = (id: string, L07: string, rawAE: string, amount: number, Business = "AHN") => ({
  "ID Number": id, Business, L07, _rawAE: rawAE, "Tháng báo cáo": MKT_MONTH, "TOTAL PAYMENT": amount,
});

test("Roster TÁCH TỈNH values are read and normalized whatever their case or diacritics", () => {
  assert.deepEqual(mktRoster().map(row => row.tachTinh), ["ha noi", "Bắc Ninh", "Thanh Hoá", undefined]);
  assert.deepEqual(
    ["ha noi", "HÀ NỘI", "TP. Hải Phòng", "THANH HOÁ", "Thanh Hóa", "hn", "Tỉnh Bắc Ninh", "Nghệ An", "vinh"].map(normalizeProvinceName),
    ["HÀ NỘI", "HÀ NỘI", "HẢI PHÒNG", "THANH HÓA", "THANH HÓA", "HÀ NỘI", "BẮC NINH", "NGHỆ AN", "NGHỆ AN"],
  );
  assert.equal(normalizeProvinceName("Lào Cai"), "LÀO CAI");
});

test("MKT Mã AE other than MKT LOCAL NORTH names its province", () => {
  assert.deepEqual(
    ["MKT HN", "MKT HY", "mkt bn", "MKT QN", "MKT VP", "MKT VINH", "MKT HP", "MKT LOCAL NORTH_HP"].map(provinceForMktAe),
    ["HÀ NỘI", "HƯNG YÊN", "BẮC NINH", "QUẢNG NINH", "VĨNH PHÚC", "NGHỆ AN", "HẢI PHÒNG", "HẢI PHÒNG"],
  );
  assert.equal(provinceForMktAe("MKT LOCAL NORTH"), "");
  // Gross Pay keeps Mã AE in _rawAE; Deductions in its Mã AE column.
  assert.equal(provinceForRow(mktGross("2", "MKT LOCAL NORTH", "MKT HY", 1)), "HƯNG YÊN");
  assert.equal(provinceForRow({ L07: "MKT LOCAL NORTH", BU: "AHN", "Mã AE": "MKT VINH" }), "NGHỆ AN");
  // A real center keeps the province of its L07.
  assert.equal(provinceForRow({ L07: "HN0001.PHY", _rawAE: "MKT HY" }), "HÀ NỘI");
});

test("MKT LOCAL NORTH rows take one province from the same employee's TÁCH TỈNH for that month", () => {
  const resolve = createMktRosterProvinceResolver(mktRoster(), MKT_MONTH);
  // Two TÁCH TỈNH values: the one with the larger Roster amount, never "A / B".
  assert.equal(provinceForRow(mktGross("1", "MKT LOCAL NORTH", "MKT LOCAL NORTH", 1), resolve), "HÀ NỘI");
  assert.equal(provinceForRow(mktGross("2", "MKT LOCAL NORTH", "MKT LOCAL NORTH", 1), resolve), "THANH HÓA");
  // Blank TÁCH TỈNH falls back to the Charge To Center.
  assert.equal(provinceForRow(mktGross("3", "MKT LOCAL NORTH", "MKT LOCAL NORTH", 1), resolve), "HƯNG YÊN");
  assert.equal(provinceForRow({ ...mktGross("1", "MKT LOCAL NORTH", "MKT LOCAL NORTH", 1), "Tháng báo cáo": "09.2026" }, resolve), "");
  assert.equal(provinceForRow(mktGross("9", "MKT LOCAL NORTH", "MKT LOCAL NORTH", 1), resolve), "");
  // Mã AE wins over the Roster; Deductions and Bulk Payment follow the same rows.
  assert.equal(provinceForRow(mktGross("1", "MKT LOCAL NORTH", "MKT BN", 1), resolve), "BẮC NINH");
  assert.equal(provinceForRow(mktGross("1", "MKT LOCAL NORTH", "MKT HN", 1), resolve), "HÀ NỘI");
  assert.equal(withProvince({ L07: "MKT LOCAL NORTH", "ID Number": "2", "Tháng báo cáo": MKT_MONTH }, resolve)[PROVINCE_COLUMN], "THANH HÓA");
  const transaction = createTransactionProvinceResolver([[mktGross("1", "MKT LOCAL NORTH", "MKT LOCAL NORTH", 1)]], resolve);
  assert.equal(transaction({ "Document ID": "1" }), "HÀ NỘI");
});

test("a filled TÁCH TỈNH wins over Roster rows that only have a Charge To Center", () => {
  const roster = readMasterMktRosterSheet([
    ["ID Number", "Charge to Center MKT", "Type", "Duration", "Amount", "TÁCH TỈNH"],
    ["5", "HN0001.PHY", "LPAR", "05:00", 500000, ""],
    ["5", "HN0002.THA", "LPAR", "01:00", 100000, "Bắc Ninh"],
  ], MKT_MONTH, "MKT LOCAL NORTH T10.2026.xlsx")!;
  const row = mktGross("5", "MKT LOCAL NORTH", "MKT LOCAL NORTH", 600000);
  assert.equal(provinceForRow(row, createMktRosterProvinceResolver(roster, MKT_MONTH)), "BẮC NINH");
  const pivot = buildPivotFromAppData([row], [], roster, MKT_MONTH);
  assert.equal(pivot.mktProvinceReconciliation[MKT_MONTH].provinces["BẮC NINH"].grossPay, 600000);
});

test("the MKT comparison by province adds up to the Gross Pay and Roster totals", () => {
  const roster = mktRoster();
  const grossRows = [
    mktGross("1", "MKT LOCAL NORTH", "MKT LOCAL NORTH", 420000),
    mktGross("2", "MKT LOCAL NORTH", "MKT HY", 50000),
    mktGross("3", "MKT LOCAL NORTH_HP", "MKT HP", 70000, "AHP"),
  ];
  for (const pivot of [
    buildPivotFromAppData(grossRows, [], roster, MKT_MONTH),
    buildPivotFromAppData(grossRows, [], [], MKT_MONTH, {
      savedRoster: refreshPivotRosterCache(extractPivotMktTypeData(), roster, MKT_MONTH),
    }),
  ]) {
    const { provinces, conflictingRoster } = pivot.mktProvinceReconciliation[MKT_MONTH];
    assert.deepEqual(provinces, {
      // Gross Pay goes whole to the province shown in the Tỉnh column; Roster
      // keeps each row's TÁCH TỈNH, as in the Roster file.
      "HÀ NỘI": { grossPay: 420000, roster: 300000 },
      "BẮC NINH": { grossPay: 0, roster: 100000 },
      "THANH HÓA": { grossPay: 0, roster: 50000 },
      "HƯNG YÊN": { grossPay: 50000, roster: 70000 },
      "HẢI PHÒNG": { grossPay: 70000, roster: 0 },
    });
    const totals = Object.values(provinces).reduce((sum, value) => ({
      grossPay: sum.grossPay + value.grossPay, roster: sum.roster + value.roster,
    }), { grossPay: 0, roster: 0 });
    assert.equal(totals.grossPay, pivot.mktReconciliation[MKT_MONTH].grossPay);
    assert.equal(totals.roster, pivot.mktReconciliation[MKT_MONTH].roster);
    // Employee Two's TÁCH TỈNH (THANH HÓA) differs from HN0001.PHY (HÀ NỘI).
    assert.equal(conflictingRoster, 50000);
  }
});

test("Gross Pay with no Roster for the employee stays visible as an unresolved province", () => {
  const pivot = buildPivotFromAppData([mktGross("9", "MKT LOCAL NORTH", "MKT LOCAL NORTH", 25000)], [], mktRoster(), MKT_MONTH);
  assert.deepEqual(pivot.mktProvinceReconciliation[MKT_MONTH].provinces[""], { grossPay: 25000, roster: 0 });
});

// NGUYEN THI MAI HIEN: two contracts in February, one transfer of 1.095.000.
const HIEN = "027307003710";
const hienGross = (center: string, amount: number, month = "02.2026") => ({
  "Tháng báo cáo": month, BU: "AHN", L07: center, CENTER: center, "ID Number": HIEN,
  "Full name": "NGUYEN THI MAI HIEN", "Bank Account Number": "3346714831", "TOTAL PAYMENT": amount,
});
const hienTransfer = (amount: number) => ({
  id: "t-hien", "Payment Serial Number": 7, "Tháng báo cáo": "02.2026", "Beneficiary Account No.": "3346714831",
  "Beneficiary Name": "NGUYEN THI MAI HIEN", "Document ID": HIEN, [TRANSACTION_AMOUNT_COLUMN]: amount,
});

test("a transfer to someone paid in two provinces is split by their Gross Pay", () => {
  const grossRows = [hienGross("Ham Nghi", 149833), hienGross("Ngo Si Lien", 945167)];
  const split = createTransactionProvinceSplitter(grossRows, provinceForRow, "02.2026");
  assert.deepEqual(split(hienTransfer(1095000)), [
    { province: "HÀ NỘI", amount: 149833, automatic: ["HÀ NỘI"] },
    { province: "BẮC NINH", amount: 945167, automatic: ["BẮC NINH"] },
  ]);
  // After a deduction the shares follow the Gross Pay ratio and still add up to the transfer.
  const reduced = split(hienTransfer(1000000));
  assert.deepEqual(reduced.map(share => share.province), ["HÀ NỘI", "BẮC NINH"]);
  assert.equal(reduced.reduce((sum, share) => sum + share.amount, 0), 1000000);
  assert.deepEqual(reduced.map(share => share.amount), [136834, 863166]);
  // One province, or no Gross Pay for the person: nothing to split.
  assert.deepEqual(createTransactionProvinceSplitter([grossRows[1]], provinceForRow, "02.2026")(hienTransfer(945167)), []);
  assert.deepEqual(split({ ...hienTransfer(1000), "Document ID": "999", "Beneficiary Account No.": "1" }), []);
  // The transfer's own month wins over other months.
  const withJanuary = [...grossRows, hienGross("TH0001.TPU", 500000, "01.2026")];
  assert.deepEqual(createTransactionProvinceSplitter(withJanuary, provinceForRow, "02.2026")(hienTransfer(1095000))
    .map(share => share.province), ["HÀ NỘI", "BẮC NINH"]);
});

test("split display rows carry their province share and point back to the transfer", () => {
  const transfer = { ...hienTransfer(1095000), [PROVINCE_COLUMN]: "HÀ NỘI / BẮC NINH" };
  const rows = splitTransactionRowByProvince(transfer, [
    { province: "HÀ NỘI", amount: 149833, automatic: ["HÀ NỘI"] },
    { province: "BẮC NINH", amount: 945167, automatic: ["BẮC NINH"] },
  ], "t-hien#0");
  assert.deepEqual(rows.map(row => [row[PROVINCE_COLUMN], row[TRANSACTION_AMOUNT_COLUMN], row._provinceSplitOf]), [
    ["HÀ NỘI", 149833, "t-hien#0"],
    ["BẮC NINH", 945167, "t-hien#0"],
  ]);
  assert.notEqual(rows[0].id, rows[1].id);
  assert.equal(rows[1]["Beneficiary Name"], "NGUYEN THI MAI HIEN");
  assert.equal(transfer[TRANSACTION_AMOUNT_COLUMN], 1095000);
  assert.deepEqual(splitTransactionRowByProvince(transfer, [], "t-hien#0"), [transfer]);
});

test("the Master workbook Transaction sheet shows one row per province", () => {
  const appData = {
    globalMonth: "02.2026",
    Sheet1_AE: { headers: [], data: [hienGross("Ham Nghi", 149833), hienGross("Ngo Si Lien", 945167)] },
    Hold_AE: { headers: [], data: [] },
    BankExport: { headers: [...BANK_TRANSACTION_EXPORT_HEADERS], data: [hienTransfer(1095000)] },
    Bank_North_AE: { headers: [], data: [] },
    Master_Roster: [],
  } as unknown as AppData;
  const transaction = createMasterExportDefinition(appData).pages.flatMap(page => page.children || [])
    .find(node => node.sheetName === "Transaction")!.table!;
  assert.deepEqual(transaction.rows.map(row => [row[PROVINCE_COLUMN], row[TRANSACTION_AMOUNT_COLUMN]]), [
    ["HÀ NỘI", 149833],
    ["BẮC NINH", 945167],
  ]);
  assert.equal(appData.BankExport.data.length, 1);
});
