import { cell, input, makeContext, value } from "../formula/helpers";
import { moveCellRange } from "../../src/modules/moveCells";

const move = (ctx, row, column, toRow, toColumn, toSheet = "id_1") =>
  moveCellRange(
    ctx,
    { sheetId: "id_1", range: { row, column } },
    { sheetId: toSheet, row: toRow, column: toColumn }
  );

describe("a moved formula keeps being recalculated", () => {
  test("on its sheet, over an overlapping block", () => {
    const ctx = makeContext();
    input(ctx, "A1", "1");
    input(ctx, "B1", "=A1*2");
    input(ctx, "B2", "=A1*3");
    move(ctx, [0, 1], [1, 1], 1, 1);
    input(ctx, "A1", "7");
    expect(cell(ctx, "B1")).toBeNull();
    expect(value(ctx, "B2")).toBe(14);
    expect(value(ctx, "B3")).toBe(21);
    expect(ctx.luckysheetfile[0].calcChain).toHaveLength(2);
  });

  test("on another sheet", () => {
    const ctx = makeContext();
    input(ctx, "A1", "1");
    input(ctx, "B1", "=A1*2");
    move(ctx, [0, 0], [1, 1], 4, 4, "id_2");
    input(ctx, "A1", "7");
    expect(cell(ctx, "E5", "id_2").f).toBe("=Sheet1!A1*2");
    expect(value(ctx, "E5", "id_2")).toBe(14);
    expect(ctx.luckysheetfile[0].calcChain).toEqual([]);
  });
});

test("a block of bordered cells is moved in linear time", () => {
  const ctx = makeContext({ rows: 600, cols: 200 });
  const [sheet] = ctx.luckysheetfile;
  sheet.config = {
    borderInfo: [
      {
        rangeType: "range",
        borderType: "border-all",
        color: "#000",
        style: "1",
        range: [{ row: [0, 299], column: [0, 199] }],
      },
    ],
  };
  ctx.config = sheet.config;
  const start = Date.now();
  move(ctx, [0, 299], [0, 199], 300, 0);
  expect(Date.now() - start).toBeLessThan(10000);
  expect(sheet.config.borderInfo).toHaveLength(60000);
});
