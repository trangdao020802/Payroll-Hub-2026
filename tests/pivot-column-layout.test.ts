import assert from "node:assert/strict";
import test from "node:test";
import { fitPivotColumns } from "../src/app/lib/utils/pivot-column-layout";

const columns = [
  { key: "no", minimum: 52, preferred: 90 },
  { key: "business", minimum: 64, preferred: 120 },
  { key: "charge", minimum: 96, preferred: 254 },
  ...["LXO", "EC", "PT-DEMO", "LDEC01", "LDEM01", "LPAR01", "LRET01", "MOTH01", "RENEWAL PROJECTS", "OTHER"]
    .map(key => ({ key: `type_${key}`, minimum: 86, preferred: key === "RENEWAL PROJECTS" ? 190 : 115 })),
  { key: "grandTotal", minimum: 112, preferred: 145 },
];

test("saved Pivot column widths fit the measured Master frame without dropping charge columns", () => {
  for (const viewport of [1220, 1350, 1500, 1800]) {
    const layout = fitPivotColumns(columns, viewport);
    assert.equal(layout.width, viewport);
    assert.equal(layout.columns.reduce((sum, column) => sum + column.width, 0), viewport);
    assert.deepEqual(layout.columns.map(column => column.key), columns.map(column => column.key));
    assert.ok(layout.columns.every((column, index) => column.width >= columns[index].minimum));
  }
});

test("a narrow Pivot frame leaves a readable internal scroll range after compression", () => {
  const layout = fitPivotColumns(columns, 390);
  assert.equal(layout.width, columns.reduce((sum, column) => sum + column.minimum, 0));
  assert.deepEqual(layout.columns.map(column => column.width), columns.map(column => column.minimum));
  assert.equal(layout.compact, true);
  const wide = fitPivotColumns(columns, 2500);
  assert.deepEqual(wide.columns.map(column => column.width), columns.map(column => column.preferred));
  assert.equal(wide.compact, false);
});
