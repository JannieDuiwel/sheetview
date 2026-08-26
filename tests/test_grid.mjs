import assert from "node:assert/strict";
import { test } from "node:test";

import {
  createViewState,
  visibleColumns,
  visibleRows,
} from "../sheetview/static/grid.js";

function makeSheet() {
  return {
    name: "S",
    headers: ["Name", "Qty"],
    rows: [
      ["Widget", 12],
      ["Gadget", 3],
      ["Doohickey", null],
    ],
  };
}

test("createViewState starts unsorted, unfiltered, all columns visible", () => {
  const view = createViewState(makeSheet());
  assert.equal(view.sort.column, null);
  assert.deepEqual(view.filters, ["", ""]);
  assert.deepEqual(view.hidden, [false, false]);
  assert.deepEqual(view.widths, [null, null]);
});

test("unsorted view returns rows in file order", () => {
  const sheet = makeSheet();
  assert.deepEqual(visibleRows(sheet, createViewState(sheet)), sheet.rows);
});

test("numeric sort compares numerically and puts blanks last", () => {
  const sheet = makeSheet();
  const view = createViewState(sheet);
  view.sort = { column: 1, direction: "asc" };
  assert.deepEqual(
    visibleRows(sheet, view).map((row) => row[1]),
    [3, 12, null],
  );
});

test("descending sort reverses", () => {
  const sheet = makeSheet();
  const view = createViewState(sheet);
  view.sort = { column: 1, direction: "desc" };
  assert.deepEqual(
    visibleRows(sheet, view).map((row) => row[1]),
    [null, 12, 3],
  );
});

test("text sort is alphabetical", () => {
  const sheet = makeSheet();
  const view = createViewState(sheet);
  view.sort = { column: 0, direction: "asc" };
  assert.deepEqual(
    visibleRows(sheet, view).map((row) => row[0]),
    ["Doohickey", "Gadget", "Widget"],
  );
});

test("filter matches substrings case-insensitively", () => {
  const sheet = makeSheet();
  const view = createViewState(sheet);
  view.filters[0] = "wid";
  assert.deepEqual(visibleRows(sheet, view), [["Widget", 12]]);
});

test("filters across columns combine with AND", () => {
  const sheet = makeSheet();
  const view = createViewState(sheet);
  view.filters[0] = "get";
  view.filters[1] = "3";
  assert.deepEqual(visibleRows(sheet, view), [["Gadget", 3]]);
});

test("sorting and filtering never mutate the sheet", () => {
  const sheet = makeSheet();
  const view = createViewState(sheet);
  view.filters[0] = "wid";
  view.sort = { column: 0, direction: "desc" };
  visibleRows(sheet, view);
  assert.deepEqual(sheet.rows[0], ["Widget", 12]);
  assert.equal(sheet.rows.length, 3);
});

test("visibleRows returns references into sheet.rows", () => {
  const sheet = makeSheet();
  const view = createViewState(sheet);
  view.sort = { column: 0, direction: "asc" };
  assert.equal(sheet.rows.indexOf(visibleRows(sheet, view)[0]), 2);
});

test("hidden columns drop out of visibleColumns", () => {
  const sheet = makeSheet();
  const view = createViewState(sheet);
  view.hidden[1] = true;
  assert.deepEqual(visibleColumns(view), [0]);
});
