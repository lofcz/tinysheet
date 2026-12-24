import { makeContext, input, value } from "../formula/helpers";
import { deleteCells, insertCells } from "../../src/modules/shiftCells";

test("ranges reaching past the sheet shift only its cells", () => {
  const ctx = makeContext({ rows: 6, cols: 4 });
  const { data } = ctx.luckysheetfile[0];
  input(ctx, "C6", "x");
  deleteCells(ctx, { row: [4, 9], column: [3, 7] }, "left");
  deleteCells(ctx, { row: [8, 9], column: [0, 0] }, "up");
  deleteCells(ctx, { row: [0, 0], column: [2, 6] }, "up");
  expect(value(ctx, "C5")).toBe("x");
  insertCells(ctx, { row: [0, 0], column: [2, 6] }, "down");
  expect(value(ctx, "C6")).toBe("x");
  expect(new Set(data.map((row) => row.length))).toEqual(new Set([4]));
});
