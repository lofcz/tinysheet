import { cell, input, makeContext } from "../formula/helpers";
import { select } from "../clipboard/helpers";
import { pasteHandlerOfPaintModel } from "../../src/modules/selection";

const from = (row, column) => ({
  dataSheetId: "id_1",
  copyRange: [{ row, column }],
});

function painted() {
  const ctx = makeContext();
  input(ctx, "A1", "x");
  Object.assign(cell(ctx, "A1"), { bl: 1, lo: 0, hi: 1 });
  ["B3", "C9", "D9"].forEach((a1) => input(ctx, a1, "y"));
  return ctx;
}

test("read-only rows, columns and workbooks are not painted", () => {
  [
    (ctx) => (ctx.config.rowReadOnly = { 2: 1 }),
    (ctx) => (ctx.config.colReadOnly = { 1: 1 }),
    (ctx) => (ctx.allowEdit = false),
  ].forEach((lock) => {
    const ctx = painted();
    lock(ctx);
    select(ctx, "B3");
    pasteHandlerOfPaintModel(ctx, from([0, 0], [0, 0]));
    expect(cell(ctx, "B3").bl).toBeUndefined();
  });
  // the block reaches further than the selected cell
  const ctx = painted();
  ctx.config.rowReadOnly = { 3: 1 };
  select(ctx, "B3");
  pasteHandlerOfPaintModel(ctx, from([0, 1], [0, 0]));
  expect(cell(ctx, "B3").bl).toBeUndefined();
});

test("a protected sheet is painted without locking and merging", () => {
  const ctx = painted();
  const { data } = ctx.luckysheetfile[0];
  data[5][0] = { v: "m", m: "m", it: 1, mc: { r: 5, c: 0, rs: 1, cs: 2 } };
  data[5][1] = { mc: { r: 5, c: 0 } };
  ctx.config = {
    authority: { sheet: 1, formatCells: 1 },
    merge: { "5_0": { r: 5, c: 0, rs: 1, cs: 2 } },
  };
  ctx.luckysheetfile[0].config = ctx.config;
  select(ctx, "B3");
  pasteHandlerOfPaintModel(ctx, from([0, 0], [0, 0]));
  expect(cell(ctx, "B3").bl).toBe(1);
  expect(cell(ctx, "B3").lo).toBeUndefined();
  expect(cell(ctx, "B3").hi).toBeUndefined();
  select(ctx, "C9");
  pasteHandlerOfPaintModel(ctx, from([5, 5], [0, 1]));
  expect(cell(ctx, "C9").it).toBe(1);
  expect(Object.keys(ctx.config.merge)).toEqual(["5_0"]);
});
