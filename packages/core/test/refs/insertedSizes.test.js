import { makeContext } from "../formula/helpers";
import { getChartDisplayBox, insertChart } from "../../src/modules/chart";
import { insertRowCol } from "../../src/modules/rowcol";

const insert = (ctx, type, index, direction = "lefttop", count = 2) =>
  insertRowCol(ctx, { type, index, count, direction, id: "id_1" });

function sheet(config) {
  const ctx = makeContext({ rows: 20, cols: 10 });
  ctx.config = config;
  ctx.luckysheetfile[0].config = config;
  ctx.visibledatarow = [];
  ctx.visibledatacolumn = [];
  return ctx;
}

const sized = () => ({
  rowlen: { 1: 40, 2: 60 },
  customHeight: { 1: 1, 2: 1 },
  columnlen: { 1: 100, 2: 30 },
  customWidth: { 1: 1, 2: 1 },
});

describe("inserted rows and columns take the size of the one before", () => {
  test.each([
    ["lefttop", 2],
    ["rightbottom", 1],
  ])("%s", (direction, index) => {
    const ctx = sheet(sized());
    insert(ctx, "row", index, direction);
    insert(ctx, "column", index, direction);
    expect(ctx.luckysheetfile[0].config).toMatchObject({
      rowlen: { 1: 40, 2: 40, 3: 40, 4: 60 },
      customHeight: { 1: 1, 2: 1, 3: 1, 4: 1 },
      columnlen: { 1: 100, 2: 100, 3: 100, 4: 30 },
      customWidth: { 1: 1, 2: 1, 3: 1, 4: 1 },
    });
  });

  test("a hidden row passes on its height, not that it is hidden", () => {
    const ctx = sheet({ ...sized(), rowhidden: { 1: 0 } });
    insert(ctx, "row", 2);
    const { config } = ctx.luckysheetfile[0];
    expect(config.rowhidden).toEqual({ 1: 0 });
    expect(config.rowlen).toEqual({ 1: 40, 2: 40, 3: 40, 4: 60 });
  });

  test("a height fitted to the content is not passed on", () => {
    const ctx = sheet({ rowlen: { 1: 40 } });
    insert(ctx, "row", 2);
    expect(ctx.luckysheetfile[0].config.rowlen).toEqual({ 1: 40 });
  });

  test("the first row and rows that extend the sheet keep the default", () => {
    const ctx = sheet({ rowlen: { 0: 40, 19: 50 }, customHeight: { 19: 1 } });
    insert(ctx, "row", 19, "rightbottom");
    insert(ctx, "row", 0);
    expect(ctx.luckysheetfile[0].config.rowlen).toEqual({ 2: 40, 21: 50 });
  });

  test("a chart moves by the size of the new rows and columns", () => {
    const ctx = sheet(sized());
    const chart = insertChart(ctx, {
      type: "column",
      range: { sheetId: "id_1", row: [0, 0], column: [0, 0] },
      left: 400,
      top: 200,
      width: 200,
      height: 100,
    });
    insert(ctx, "row", 2);
    insert(ctx, "column", 2);
    const moved = ctx.luckysheetfile[0].charts[0];
    expect(moved).toMatchObject({ top: 200 + 2 * 41, left: 400 + 2 * 101 });
    expect(getChartDisplayBox(ctx, chart.id)).toEqual({
      top: 282,
      left: 602,
      width: 200,
      height: 100,
    });
  });
});
