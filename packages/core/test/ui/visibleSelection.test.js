import {
  getSelectionStats,
  scrollSplitPane,
  setSplitPosition,
} from "../../src";
import { contextFactory } from "../factories/context";

const num = (v) => ({ v, m: String(v), ct: { fa: "General", t: "n" } });

const makeCtx = (config, extra = {}) =>
  contextFactory({
    config,
    luckysheet_select_save: [
      { row: [0, 3], column: [0, 1], row_focus: 0, column_focus: 0 },
    ],
    luckysheetfile: [
      {
        id: "id_1",
        name: "Sheet1",
        config,
        data: [1, 2, 4, 8].map((v) => [num(v), num(v * 100)]),
        frozen: {
          type: "rangeRow",
          split: true,
          top: 0,
          range: { row_focus: 1, column_focus: 0 },
        },
      },
    ],
    ...extra,
  });

test("the status bar aggregates the visible cells of the selection", () => {
  expect(getSelectionStats(makeCtx({})).sum).toBe(1515);
  const s = getSelectionStats(
    makeCtx({ rowhidden: { 1: 0, 2: 0 }, colhidden: { 1: 0 } })
  );
  expect([s.count, s.sum, s.max]).toEqual([2, 9, 8]);
});

describe("split panes", () => {
  const frozen = (ctx) => ctx.luckysheetfile[0].frozen;

  test("a pane scrolls by visible rows and keeps as many of them", () => {
    // 10 rows, 2 to 6 hidden
    const heights = [20, 20, 0, 0, 0, 0, 0, 20, 20, 20];
    let edge = 0;
    const ctx = makeCtx(
      {},
      { visibledatarow: heights.map((h) => (edge += h)) }
    );
    expect(scrollSplitPane(ctx, "row", 1)).toBe(true);
    expect([frozen(ctx).top, frozen(ctx).range.row_focus]).toEqual([1, 7]);
    expect(scrollSplitPane(ctx, "row", 9)).toBe(true);
    expect([frozen(ctx).top, frozen(ctx).range.row_focus]).toEqual([8, 9]);
    expect(scrollSplitPane(ctx, "row", 1)).toBe(false);
    expect(scrollSplitPane(ctx, "row", -9)).toBe(true);
    expect([frozen(ctx).top, frozen(ctx).range.row_focus]).toEqual([0, 1]);
  });

  test("a bar does not move in a workbook that can only be read", () => {
    const ctx = makeCtx({}, { allowEdit: false });
    setSplitPosition(ctx, "row", null);
    expect(frozen(ctx).range.row_focus).toBe(1);
  });
});
