import assert from "node:assert/strict";
import { test } from "node:test";

import {
  coerceInput,
  columnIsNumeric,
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

test("coerceInput keeps numbers numeric when they still parse", () => {
  assert.equal(coerceInput("42", 12), 42);
  assert.equal(coerceInput("3.5", 12), 3.5);
});

test("coerceInput falls back to text when a number no longer parses", () => {
  assert.equal(coerceInput("n/a", 12), "n/a");
});

test("coerceInput leaves text as text even when numeric-looking", () => {
  assert.equal(coerceInput("007", "abc"), "007");
});

test("coerceInput turns blanks into null", () => {
  assert.equal(coerceInput("   ", 12), null);
  assert.equal(coerceInput("", "abc"), null);
});

test("coerceInput trims surrounding whitespace", () => {
  assert.equal(coerceInput("  hi  ", "abc"), "hi");
});

test("coerceInput treats a blank previous value as text", () => {
  assert.equal(coerceInput("5", null), "5");
});

test("coerceInput uses the column when the previous value was blank", () => {
  assert.equal(coerceInput("5", null, true), 5);
  assert.equal(coerceInput("5", null, false), "5");
  assert.equal(coerceInput("n/a", null, true), "n/a");
});

test("columnIsNumeric reads the column, not one cell", () => {
  const sheet = {
    name: "S",
    headers: ["Qty", "Code"],
    rows: [
      [1, "A1"],
      [2, "B2"],
      [null, null],
    ],
  };
  assert.equal(columnIsNumeric(sheet, 0), true);
  assert.equal(columnIsNumeric(sheet, 1), false);
});
