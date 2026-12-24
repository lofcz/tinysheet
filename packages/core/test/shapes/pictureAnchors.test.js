import { makeContext, input } from "../formula/helpers";
import { ensureImageAnchors, getImageBox } from "../../src/modules/imageAnchor";
import { deleteRowCol, insertRowCol } from "../../src/modules/rowcol";
import { insertCells } from "../../src/modules/shiftCells";
import { moveCellRange } from "../../src/modules/moveCells";

// rows are 20 px high, columns 74 px wide
const id = "id_1";
const picture = (more) => ({
  id: "p",
  src: "data:image/png;base64,AAAA",
  left: 74 + 10,
  top: 40 + 5,
  width: 100,
  height: 30,
  ...more,
});

/** A picture over B3:C4. */
function setup(more) {
  const ctx = makeContext();
  ctx.defaultrowlen = 19;
  ctx.defaultcollen = 73;
  ctx.config = {};
  const [sheet] = ctx.luckysheetfile;
  sheet.config = ctx.config;
  sheet.images = [picture(more)];
  ctx.insertedImgs = sheet.images;
  return ctx;
}

const images = (ctx, i = 0) => ctx.luckysheetfile[i].images ?? [];
/** What is stored, which the current geometry agrees with. */
function box(ctx, i = 0) {
  const sheet = ctx.luckysheetfile[i];
  const { left, top, width, height } = sheet.images[0];
  const stored = { left, top, width, height };
  expect(getImageBox(ctx, sheet.id, sheet.images[0])).toEqual(stored);
  if (i === 0) expect(ctx.insertedImgs).toBe(sheet.images);
  return stored;
}
const rows = (index, count = 1) => ({
  type: "row",
  index,
  count,
  direction: "lefttop",
  id,
});

describe("pictures move with their cells", () => {
  test("inserted and deleted rows and columns", () => {
    const ctx = setup();
    const start = { left: 84, top: 45, width: 100, height: 30 };
    insertRowCol(ctx, rows(0, 2));
    expect(box(ctx)).toEqual({ ...start, top: 85 });
    deleteRowCol(ctx, { type: "row", start: 0, end: 1, id });
    expect(box(ctx)).toEqual(start);
    // inside or below it, it keeps its place and size
    insertRowCol(ctx, rows(3));
    insertRowCol(ctx, rows(9));
    expect(box(ctx)).toEqual(start);
    insertRowCol(ctx, { ...rows(1), type: "column" });
    expect(box(ctx)).toEqual({ ...start, left: 158 });
    deleteRowCol(ctx, { type: "row", start: 1, end: 6, id });
    expect(box(ctx)).toEqual({ ...start, left: 158, top: 20 });
  });

  test("resized and hidden rows", () => {
    const ctx = setup();
    ensureImageAnchors(ctx, id);
    ctx.visibledatarow = [];
    ctx.config.rowlen = { 0: 59 };
    ctx.config.rowhidden = { 1: 0 };
    expect(getImageBox(ctx, id, images(ctx)[0])).toEqual({
      left: 84,
      top: 65,
      width: 100,
      height: 30,
    });
  });

  test("cells cut and pasted, also to another sheet, and shifted cells", () => {
    const ctx = setup();
    const range = { row: [2, 3], column: [1, 2] };
    input(ctx, "B3", "x");
    moveCellRange(
      ctx,
      { sheetId: id, range },
      { sheetId: id, row: 6, column: 3 }
    );
    expect(box(ctx)).toMatchObject({ left: 74 * 3 + 10, top: 125 });
    insertCells(ctx, { row: [6, 7], column: [0, 0] }, "right");
    expect(box(ctx)).toMatchObject({ left: 74 * 4 + 10, top: 125 });
    moveCellRange(
      ctx,
      { sheetId: id, range: { row: [6, 7], column: [4, 5] } },
      { sheetId: "id_2", row: 0, column: 0 }
    );
    expect(images(ctx)).toEqual([]);
    expect(box(ctx, 1)).toMatchObject({ left: 10, top: 5 });
  });

  test("as the imported anchor says", () => {
    const sized = setup({ type: "1" });
    insertRowCol(sized, rows(3));
    expect(box(sized).height).toBe(50);
    deleteRowCol(sized, { type: "row", start: 2, end: 4, id });
    expect(images(sized)).toEqual([]);
    const fixed = setup({ type: "3" });
    insertRowCol(fixed, rows(0));
    expect(box(fixed).top).toBe(45);
  });
});
