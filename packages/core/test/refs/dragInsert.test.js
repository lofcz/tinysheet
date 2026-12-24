import { makeContext, input, values, cell } from "../formula/helpers";
import { select } from "../clipboard/helpers";
import {
  moveCellRange,
  onCellsMoveEnd,
  onCellsMoveStart,
} from "../../src/modules/moveCells";

/** 1, 2, 3 in A1:A3; the border of the selection dragged to `y`. */
function drag(config, keys = {}, y = 102, active = 0) {
  const ctx = makeContext();
  Object.assign(ctx, {
    visibledatarow: Array.from({ length: 12 }, (_, i) => (i + 1) * 20),
    visibledatacolumn: Array.from({ length: 8 }, (_, i) => (i + 1) * 74),
    rowHeaderWidth: 0,
    columnHeaderHeight: 0,
    luckysheetCellUpdate: [],
  });
  ["1", "2", "3"].forEach((v, i) => input(ctx, `A${i + 1}`, v));
  Object.assign(ctx.config, config);
  ctx.luckysheetfile[0].config = ctx.config;
  select(ctx, "A1", "A3");
  ctx.luckysheet_select_save[0].row_focus = active;
  const container = document.createElement("div");
  container.getBoundingClientRect = () => ({
    left: 0,
    top: 0,
    width: 500,
    height: 300,
    right: 500,
    bottom: 300,
  });
  const at = (pageY) => ({
    pageX: 35,
    pageY,
    clientX: 35,
    clientY: pageY,
    ctrlKey: false,
    metaKey: false,
    shiftKey: false,
    stopPropagation() {},
    ...keys,
  });
  const cache = { freezen: {} };
  onCellsMoveStart(ctx, cache, at(2), null, null, container);
  cache.dragCellStartPos = undefined;
  onCellsMoveEnd(ctx, cache, at(y), null, null, container);
  return ctx;
}

const column = (ctx) => values(ctx, "A1", "A9").map(([v]) => v ?? null);
const nothing = [1, 2, 3, null, null, null, null, null, null];

describe("dragging cells by the border of the selection", () => {
  test("Shift inserts them where they are dropped", () => {
    expect(column(drag({}, { shiftKey: true }))).toEqual([
      null,
      null,
      1,
      2,
      3,
      null,
      null,
      null,
      null,
    ]);
  });

  test.each([
    ["the target", { rowReadOnly: { 7: 1 } }],
    ["a row that would shift", { rowReadOnly: { 10: 1 } }],
    ["a cell of the source", { cellReadOnly: { "1_0": 1 } }],
  ])("a read-only row in the way changes nothing: %s", (_, config) => {
    expect(column(drag(config, { shiftKey: true }))).toEqual(nothing);
  });

  test.each([
    ["move", {}],
    ["copy", { ctrlKey: true }],
  ])("nor does a %s onto a read-only row", (_, keys) => {
    const ctx = drag({ rowReadOnly: { 7: 1 } }, keys);
    expect(column(ctx)).toEqual(nothing);
    expect(ctx.luckysheet_select_save[0].row).toEqual([0, 2]);
  });

  test("several ranges stay where they are", () => {
    const ctx = makeContext();
    ctx.luckysheet_select_save = [
      { row: [0, 0], column: [0, 0] },
      { row: [2, 2], column: [0, 0] },
    ];
    onCellsMoveStart(ctx, {}, {}, null, null, null);
    expect(ctx.luckysheet_cell_selected_move).toBeFalsy();
  });

  test("the active cell goes with its cell", () => {
    const ctx = drag({}, {}, 102, 1);
    expect(column(ctx).slice(5, 8)).toEqual([1, 2, 3]);
    expect(ctx.luckysheet_select_save[0]).toMatchObject({
      row: [5, 7],
      row_focus: 6,
    });
  });
});

describe("moving cells", () => {
  const toOtherSheet = (ctx) => {
    ctx.currentSheetId = "id_2";
    ctx.config = ctx.luckysheetfile[1].config ??= {};
    return moveCellRange(
      ctx,
      { sheetId: "id_1", range: { row: [0, 2], column: [0, 0] } },
      { sheetId: "id_2", row: 0, column: 0 }
    );
  };

  test("read-only cells of another sheet stay", () => {
    const ctx = makeContext();
    input(ctx, "A1", "1");
    ctx.luckysheetfile[0].config = { rowReadOnly: { 0: 1 } };
    expect(toOtherSheet(ctx)).toBe(false);
    expect(cell(ctx, "A1").v).toBe(1);
  });

  test("hidden rows keep their borders", () => {
    const ctx = makeContext();
    ctx.config = {
      rowhidden: { 1: 0 },
      borderInfo: [
        {
          rangeType: "range",
          borderType: "border-all",
          style: "1",
          color: "#000",
          range: [{ row: [0, 2], column: [0, 0] }],
        },
      ],
    };
    ctx.luckysheetfile[0].config = ctx.config;
    toOtherSheet(ctx);
    expect(
      ctx.luckysheetfile[1].config.borderInfo.map((b) => b.value.row_index)
    ).toEqual([0, 1, 2]);
  });
});
