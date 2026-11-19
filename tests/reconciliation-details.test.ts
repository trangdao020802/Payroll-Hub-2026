import assert from "node:assert/strict";
import test from "node:test";
import { createRequire } from "node:module";
import { build } from "esbuild";
import { INITIAL_APP_DATA } from "../src/app/constants/initial-data";
import { calculateReconciliationTotals } from "../src/app/lib/utils/reconciliation-sync";
import type { AppData, TableData } from "../src/app/types";

const table = (data: TableData["data"]): TableData => ({ headers: [], data });

function fixture(savedGrossOnly = false): AppData {
  const gross = ["ONE", "TWO"].map((name, index) => ({
    "Tháng báo cáo": "10.2026",
    "ID Number": `TEST-${name}`,
    "Full name": `TEST EMPLOYEE ${name}`,
    "Bank Account Number": `001111111${index}`,
    "TOTAL PAYMENT": 1_000,
    Business: "AHN",
  }));
  const previous = { ...gross[0], "Tháng báo cáo": "09.2026", "TOTAL PAYMENT": 700 };
  return {
    ...structuredClone(INITIAL_APP_DATA),
    globalMonth: "10.2026",
    Sheet1_AE: table(savedGrossOnly ? [previous] : [previous, ...gross]),
    SavedGrossPayByMonth: { "10.2026": table(gross) },
    BankExport: table(gross.map(row => ({
      "Tháng báo cáo": row["Tháng báo cáo"],
      "Document ID": row["ID Number"],
      "Beneficiary Name": row["Full name"],
      "Beneficiary Account No.": row["Bank Account Number"],
      "Payment Amount": row["TOTAL PAYMENT"],
      BU: "AHN",
    }))),
    Bank_North_AE: table([]),
    Hold_AE: table([]),
    TransactionActivity: { lastAction: "saved", saveVersion: 1, editCount: 0 },
    TransactionMonthCache: { activePeriod: "2026-10", months: {} },
  };
}

async function reconciliationRenderer() {
  const bundle = await build({
    stdin: {
      resolveDir: process.cwd(),
      contents: `
        import React from 'react';
        import {renderToStaticMarkup} from 'react-dom/server';
        import {BulkPayment} from './src/app/pages/04-balance/BulkPayment';
        import {state} from 'reconciliation-test-state';
        export function render(appData) {
          state.data = appData;
          const oldLocal = globalThis.localStorage;
          const oldSession = globalThis.sessionStorage;
          globalThis.localStorage = {getItem(key){return key === 'bulk_payment_right_tab' ? 'reconcile' : null;},setItem(){},removeItem(){}};
          globalThis.sessionStorage = {getItem(){return null;},setItem(){},removeItem(){}};
          try { return renderToStaticMarkup(React.createElement(BulkPayment, {showLeftCard:false})); }
          finally { globalThis.localStorage = oldLocal; globalThis.sessionStorage = oldSession; }
        }
      `,
    },
    bundle: true, write: false, platform: "node", format: "cjs", packages: "external", jsx: "automatic",
    plugins: [{
      name: "reconciliation-test-context",
      setup(builder) {
        builder.onResolve({ filter: /AppDataContext$|^reconciliation-test-state$/ }, () => ({ path: "state", namespace: "reconciliation-test" }));
        builder.onResolve({ filter: /CloudWorkspaceContext$/ }, () => ({ path: "cloud", namespace: "reconciliation-test" }));
        builder.onResolve({ filter: /supabaseClient$/ }, () => ({ path: "supabase", namespace: "reconciliation-test" }));
        builder.onLoad({ filter: /.*/, namespace: "reconciliation-test" }, ({ path }) => ({
          loader: "js",
          contents: path === "state"
            ? `export const state={data:null}; export function useAppData(){return {appData:state.data,updateAppData(){},isLoading:false};}`
            : path === "cloud" ? `export function useCloudWorkspace(){return null;}`
              : `export const supabase=null; export function isSupabaseConfigured(){return false;}`,
        }));
      },
    }],
  });
  const module = { exports: {} as { render: (data: AppData) => string } };
  new Function("require", "module", "exports", bundle.outputFiles[0].text)(createRequire(import.meta.url), module, module.exports);
  return (data: AppData) => {
    const html = module.exports.render(data);
    const detail = html.match(/<table[^>]*aria-label="Đối chiếu tiền Reconcile"[\s\S]*?<\/table>/)?.[0];
    assert.ok(detail, "the normal Reconcile table must render");
    return detail;
  };
}

test("Reconcile details use the same monthly Gross Pay as the totals", async (t) => {
  const render = await reconciliationRenderer();
  for (const savedGrossOnly of [false, true]) {
    await t.test(savedGrossOnly ? "Gross Pay restored only from the saved month" : "working Gross Pay contains multiple months", () => {
      const data = fixture(savedGrossOnly);
      assert.equal(calculateReconciliationTotals(data).variance, 0);
      const detail = render(data);
      assert.doesNotMatch(detail, /CHÊNH LỆCH|Không tìm thấy trong Sheet1 AE|unmatched-combined/);
      assert.match(detail, /Không tìm thấy giao dịch nào phù hợp/);
    });
  }

  await t.test("current HOLD and a prior-month ADD reconcile without false amount warnings", () => {
    const data = fixture();
    data.Hold_AE = table([
      {
        ...data.Sheet1_AE.data[1], "TOTAL PAYMENT": -100,
        "Nghiệp vụ": "Hold", "Sheet Source": "Hold T10", "Tháng phát sinh": "10.2026",
      },
      {
        ...data.Sheet1_AE.data[2], "TOTAL PAYMENT": 50,
        "Nghiệp vụ": "Add", "Sheet Source": "Hold T9", "Tháng phát sinh": "09.2026",
      },
    ]);
    data.BankExport.data[0]["Payment Amount"] = 900;
    data.BankExport.data[1]["Payment Amount"] = 1_050;
    assert.equal(calculateReconciliationTotals(data).variance, 0);
    const detail = render(data);
    assert.doesNotMatch(detail, /CHÊNH LỆCH/);
    assert.match(detail, /Không tìm thấy giao dịch nào phù hợp/);
  });

  await t.test("an account mismatch is still reported after the amounts match", () => {
    const data = fixture();
    data.BankExport.data[0]["Beneficiary Account No."] = "0099999999";
    assert.equal(calculateReconciliationTotals(data).variance, 0);
    const detail = render(data);
    assert.match(detail, /SAI\/THIẾU THÔNG TIN/);
    assert.match(detail, /TEST EMPLOYEE ONE/);
    assert.doesNotMatch(detail, /CHÊNH LỆCH/);
  });

  await t.test("real employee differences remain visible when the total difference is zero", () => {
    const data = fixture();
    data.BankExport.data[0]["Payment Amount"] = 1_100;
    data.BankExport.data[1]["Payment Amount"] = 900;
    assert.equal(calculateReconciliationTotals(data).variance, 0);
    const detail = render(data);
    assert.match(detail, /CHÊNH LỆCH/);
    assert.match(detail, /TEST EMPLOYEE ONE/);
    assert.match(detail, /TEST EMPLOYEE TWO/);
    assert.match(detail, /\+100/);
    assert.match(detail, /-100/);
  });
});
