import { makeContext, input, value } from "../formula/helpers";
import { deleteCells, insertCells } from "../../src/modules/shiftCells";
import { createTable } from "../../src/modules/tables";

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

test.each([
  ["down", { row: [0, 1], column: [1, 2] }, [8, 4], [4, 7], [1, 2]],
  ["right", { row: [2, 5], column: [0, 1] }, [6, 5], [2, 5], [3, 4]],
])(
  "the sheet makes room for the blank cells of a table moved %s",
  (direction, range, size, row, column) => {
    const ctx = makeContext({ rows: 6, cols: 4 });
    const table = { row: [2, 5], column: [1, 2] };
    createTable(ctx, "id_1", table, { hasHeaders: false });
    ctx.luckysheetfile[0].data.forEach((cells) => cells.fill(null));
    insertCells(ctx, range, direction);
    const [{ data, tables }] = ctx.luckysheetfile;
    expect(tables[0].range).toEqual({ row, column });
    expect([data.length, data[0].length]).toEqual(size);
  }
);
