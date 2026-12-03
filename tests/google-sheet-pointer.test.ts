import assert from "node:assert/strict";
import test from "node:test";
import { getExcelFileBuffer } from "../src/app/lib/utils/data-utils";
import { googleRosterWorkbookUrl } from "../src/app/lib/utils/roster-spreadsheet";

test("Google Sheet pointer accepts URL, document ID and resource ID exports", async (t) => {
  const requests: string[] = [];
  t.mock.method(globalThis, "fetch", async (_url: string, init: RequestInit) => {
    assert.equal(JSON.parse(String(init.body)).rosterDates, undefined);
    requests.push(JSON.parse(String(init.body)).url);
    return new Response("CENTER,TOTAL PAYMENT\nOcean Park,30000", {
      headers: { "content-type": "text/csv", "x-spreadsheet-name": "payroll.csv" },
    });
  });
  for (const pointer of [
    { url: "https://docs.google.com/spreadsheets/d/payroll-url" },
    { doc_id: "payroll-document" },
    { resource_id: "spreadsheet:payroll-resource" },
  ]) {
    const result = await getExcelFileBuffer(new File([JSON.stringify(pointer)], "payroll.gsheet"));
    assert.equal(result.name, "payroll.csv");
    assert.equal(new TextDecoder().decode(result.buffer), "CENTER,TOTAL PAYMENT\nOcean Park,30000");
  }
  assert.deepEqual(requests, [
    "https://docs.google.com/spreadsheets/d/payroll-url",
    "https://docs.google.com/spreadsheets/d/payroll-document",
    "https://docs.google.com/spreadsheets/d/payroll-resource",
  ]);
});

test("Roster pointer fallback preserves the requested tab and avoids formatted CSV", async (t) => {
  const base = "https://docs.google.com/spreadsheets/d/abcdefghijklmnopqrst";
  const link = base + "/edit#gid=0";
  const calls: string[] = [];
  t.mock.method(globalThis, "fetch", async (url: string, init: RequestInit) => {
    calls.push(url);
    if (url === "/api/gs-export") {
      assert.deepEqual(JSON.parse(String(init.body)), { url: link, rosterDates: true });
      return new Response("Unavailable", { status: 503 });
    }
    return new Response("PK-test");
  });
  const result = await getExcelFileBuffer(new File([link], "VQN.gsheet"), true);
  assert.deepEqual(calls, ["/api/gs-export", base + "/export?format=xlsx&gid=0&single=true"]);
  assert.equal(result.name, "VQN.xlsx");
  assert.equal(googleRosterWorkbookUrl(base + "/edit"), base + "/export?format=xlsx");
  const published = "https://docs.google.com/spreadsheets/d/e/abcdefghijklmnopqrst";
  assert.equal(googleRosterWorkbookUrl(published + "/pubhtml?gid=17"), published + "/pub?output=xlsx&gid=17&single=true");
});

test("Google Sheet pointer rejects malformed JSON and missing links", async () => {
  await assert.rejects(getExcelFileBuffer(new File(["{bad json"], "payroll.gsheet")), /không hợp lệ/);
  await assert.rejects(getExcelFileBuffer(new File(["{}"], "payroll.gsheet")), /không chứa đường dẫn/);
});
