import { makeContext, input, values } from "../formula/helpers";
import {
  deleteRowCol,
  insertRowCol,
  visibleRowSpans,
} from "../../src/modules/rowcol";

/** A list in A1:B6 whose rows 3 and 4 are hidden by the filter of column B. */
function filtered() {
  const ctx = makeContext({ rows: 8, cols: 4 });
  for (let r = 1; r <= 6; r += 1) input(ctx, `A${r}`, `${r}`);
  const file = ctx.luckysheetfile[0];
  file.filter_select = { row: [0, 5], column: [0, 1] };
  file.filter = {
    1: {
      rowhidden: { 2: 0, 3: 0 },
      cindex: 1,
      str: 0,
      edr: 5,
      stc: 0,
      edc: 1,
    },
  };
  ctx.config = { rowhidden: { 2: 0, 3: 0, 7: 0 } };
  file.config = ctx.config;
  ctx.filter = file.filter;
  ctx.luckysheet_filter_save = file.filter_select;
  return ctx;
}

const remove = (ctx, type, start, end = start) =>
  deleteRowCol(ctx, { type, start, end, id: "id_1" });

describe("deleting in a filtered list", () => {
  test("visibleRowSpans leaves out the rows of the filter only", () => {
    const ctx = filtered();
    expect(visibleRowSpans(ctx, 1, 7)).toEqual([
      [1, 1],
      [4, 7],
    ]);
    expect(visibleRowSpans(ctx, 2, 3)).toEqual([]);
    visibleRowSpans(ctx, 1, 4)
      .reverse()
      .forEach(([start, end]) => remove(ctx, "row", start, end));
    expect(values(ctx, "A1", "A4")).toEqual([[1], [3], [4], [6]]);
  });

  test("without its header the filter and its hidden rows go", () => {
    const ctx = filtered();
    remove(ctx, "row", 0);
    expect(Object.keys(ctx.config.rowhidden)).toEqual(["6"]);
    expect(ctx.luckysheetfile[0].filter_select).toBeUndefined();
    expect(ctx.luckysheet_filter_save).toBeUndefined();
    expect(ctx.filter).toEqual({});
  });

  test("without the filtered column its rows are shown", () => {
    const ctx = filtered();
    remove(ctx, "column", 1);
    expect(Object.keys(ctx.config.rowhidden)).toEqual(["7"]);
    expect(ctx.luckysheetfile[0].filter_select.column).toEqual([0, 0]);
  });

  test("rows another filter hides stay hidden", () => {
    const ctx = filtered();
    const file = ctx.luckysheetfile[0];
    file.filter[0] = { ...file.filter[1], cindex: 0, rowhidden: { 3: 0 } };
    remove(ctx, "column", 1);
    expect(Object.keys(ctx.config.rowhidden)).toEqual(["3", "7"]);
  });

  test("the advanced filter moves with its rows", () => {
    const ctx = filtered();
    const file = ctx.luckysheetfile[0];
    file.filter = undefined;
    file.filter_select = undefined;
    file.advancedFilter = {
      list: { row: [0, 5], column: [0, 1] },
      hidden: [2, 3],
    };
    insertRowCol(ctx, {
      type: "row",
      index: 1,
      count: 2,
      direction: "lefttop",
      id: "id_1",
    });
    expect(file.advancedFilter).toEqual({
      list: { row: [0, 7], column: [0, 1] },
      hidden: [4, 5],
    });
    remove(ctx, "row", 4);
    expect(file.advancedFilter.hidden).toEqual([4]);
    expect(Object.keys(ctx.config.rowhidden)).toEqual(["4", "8"]);
    remove(ctx, "column", 0, 1);
    expect(file.advancedFilter).toBeUndefined();
    expect(Object.keys(ctx.config.rowhidden)).toEqual(["8"]);
  });
});
