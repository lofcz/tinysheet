import { makeContext, input } from "../formula/helpers";
import { deleteCells, insertCells } from "../../src/modules/shiftCells";

const filterOf = (cindex, rows) => ({
  rowhidden: Object.fromEntries(rows.map((r) => [r, 0])),
  cindex,
  str: 0,
  edr: 5,
  stc: 0,
  edc: 1,
});

/** A1:B6; column B's filter hides rows 3 and 4, row 8 is hidden by hand. */
function filtered() {
  const ctx = makeContext({ rows: 10, cols: 5 });
  for (let r = 1; r <= 6; r += 1) input(ctx, `A${r}`, `${r}`);
  const file = ctx.luckysheetfile[0];
  file.filter_select = { row: [0, 5], column: [0, 1] };
  file.filter = { 1: filterOf(1, [2, 3]) };
  ctx.config = { rowhidden: { 2: 0, 3: 0, 7: 0 } };
  file.config = ctx.config;
  ctx.filter = file.filter;
  ctx.luckysheet_filter_save = file.filter_select;
  return ctx;
}

const hidden = (ctx) => {
  expect(ctx.luckysheetfile[0].config.rowhidden).toEqual(ctx.config.rowhidden);
  return Object.keys(ctx.config.rowhidden).map(Number);
};

describe("deleted and inserted cells of a filtered list", () => {
  test("the rows of a removed filter are shown again", () => {
    const ctx = filtered();
    deleteCells(ctx, { row: [0, 5], column: [0, 1] }, "up");
    expect(ctx.luckysheetfile[0].filter_select).toBeUndefined();
    expect(hidden(ctx)).toEqual([7]);
  });

  test("the rows of a removed column's filter are shown again", () => {
    const ctx = filtered();
    deleteCells(ctx, { row: [0, 5], column: [1, 1] }, "left");
    expect(ctx.luckysheetfile[0].filter).toEqual({});
    expect(hidden(ctx)).toEqual([7]);
  });

  test("rows another column or the advanced filter hides stay hidden", () => {
    const ctx = filtered();
    const file = ctx.luckysheetfile[0];
    file.filter[0] = filterOf(0, [3]);
    file.advancedFilter = {
      list: { row: [0, 5], column: [3, 4] },
      hidden: [2],
    };
    deleteCells(ctx, { row: [0, 5], column: [1, 1] }, "left");
    expect(hidden(ctx)).toEqual([2, 3, 7]);
  });

  test("the hidden rows move down with the list", () => {
    const ctx = filtered();
    insertCells(ctx, { row: [0, 0], column: [0, 1] }, "down");
    const file = ctx.luckysheetfile[0];
    expect(file.filter_select.row).toEqual([1, 6]);
    expect(Object.keys(file.filter[1].rowhidden)).toEqual(["3", "4"]);
    expect(hidden(ctx)).toEqual([3, 4, 7]);
  });
});
