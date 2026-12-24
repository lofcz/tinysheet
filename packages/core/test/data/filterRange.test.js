import { input, makeContext } from "../formula/helpers";
import {
  createFilter,
  getColumnFilterCondition,
  reapplyFilter,
  saveFilter,
} from "../../src/modules/filter";

const hiddenRows = (ctx) => Object.keys(ctx.config.rowhidden ?? {}).map(Number);

const list = () => {
  const ctx = makeContext();
  Object.entries({
    B2: "Name",
    C2: "Town",
    B3: "Ann",
    C3: "Brno",
    B4: "Bob",
    B5: "ann",
    C5: "Praha",
    B8: "apart",
  }).forEach(([a1, text]) => input(ctx, a1, text));
  return ctx;
};
const filterOf = (ctx, row, column) => {
  ctx.luckysheet_select_save = [
    { row, column, row_focus: row[0], column_focus: column[0] },
  ];
  createFilter(ctx);
  const save = ctx.luckysheet_filter_save;
  return save && [save.row, save.column];
};

describe("the range of a new AutoFilter", () => {
  test("one cell stands for the list around it", () => {
    expect(filterOf(list(), [3, 3], [2, 2])).toEqual([
      [1, 4],
      [1, 2],
    ]);
  });

  test("a selected header row is extended down the list", () => {
    expect(filterOf(list(), [1, 1], [1, 2])).toEqual([
      [1, 4],
      [1, 2],
    ]);
  });

  test("other selections are taken as they are", () => {
    expect(filterOf(list(), [1, 3], [1, 1])).toEqual([
      [1, 3],
      [1, 1],
    ]);
  });

  test("there is none around an empty cell on its own", () => {
    expect(filterOf(list(), [10, 10], [6, 6])).toBeUndefined();
  });
});

test("Reapply runs a value list on changed cells, in any case", () => {
  const ctx = list();
  filterOf(ctx, [1, 1], [1, 1]);
  saveFilter(ctx, true, { 2: 0, 4: 0 }, { type: "values" }, 1, 4, 1, 1, 2);
  expect(getColumnFilterCondition(ctx, 1)).toEqual({
    type: "values",
    hidden: ["Ann"],
  });
  input(ctx, "B4", "ANN");
  input(ctx, "B3", "Cyril");
  reapplyFilter(ctx);
  expect(hiddenRows(ctx)).toEqual([3, 4]);
});
