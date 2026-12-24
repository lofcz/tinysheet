import {
  expectUndoRedo,
  makeHost,
  sheetOf,
  type,
} from "../editing/historyHarness";
import {
  advancedFilter,
  clearAdvancedFilter,
} from "../../src/modules/advancedFilter";
import {
  applyFilterCondition,
  clearAllFilterConditions,
  clearFilter,
  createFilter,
} from "../../src/modules/filter";

const list = { row: [0, 5], column: [0, 0] };
const hidden = ({ ctx }) =>
  Object.keys(ctx.luckysheetfile[0].config.rowhidden ?? {}).map(Number);

/** A1:A6 is a list of 1..5; the advanced filter keeps those above 3. */
function sheet() {
  const host = makeHost();
  ["n", 1, 2, 3, 4, 5].forEach((v, r) => type(host, `A${r + 1}`, `${v}`));
  type(host, "D1", "n");
  type(host, "D2", ">3");
  host.act((d) => {
    d.config = d.luckysheetfile[0].config;
  });
  return host;
}

const advanced = (host) =>
  host.act((d) =>
    advancedFilter(d, { list, criteria: { row: [0, 1], column: [3, 3] } })
  );

/** Keeps what is above 2. */
const auto = (host) =>
  host.act((d) => {
    d.luckysheet_select_save = [{ ...list, row_focus: 0, column_focus: 0 }];
    createFilter(d);
    applyFilterCondition(d, 0, {
      type: "custom",
      op1: "greaterThan",
      value1: "2",
    });
  });

test("clearing the advanced filter keeps the rows the AutoFilter hides", () => {
  const host = sheet();
  advanced(host);
  expect(hidden(host)).toEqual([1, 2, 3]);
  auto(host);
  expect(hidden(host)).toEqual([1, 2, 3]);
  expectUndoRedo(host, () => host.act((d) => clearAdvancedFilter(d)));
  expect(hidden(host)).toEqual([1, 2]);
  expect(sheetOf(host.ctx).advancedFilter).toBeUndefined();
});

test.each([
  ["its conditions", clearAllFilterConditions],
  ["the AutoFilter", clearFilter],
])("clearing %s keeps the rows the advanced filter hides", (_what, clear) => {
  const orders = [
    [advanced, auto],
    [auto, advanced],
  ];
  orders.forEach((filters) => {
    const host = sheet();
    filters.forEach((filter) => filter(host));
    host.act((d) => clear(d));
    expect(hidden(host)).toEqual([1, 2, 3]);
    host.act((d) => clearAdvancedFilter(d));
    expect(hidden(host)).toEqual([]);
  });
});
