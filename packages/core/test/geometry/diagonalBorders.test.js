import { makeContext } from "../formula/helpers";
import { getBorderInfoComputeRange } from "../../src/modules/border";
import { borderEntriesForCell } from "../../src/modules/moveCells";
import {
  TABLE_STYLES,
  tableCellFormatter,
  tableStyleNamed,
} from "../../src/modules/tables";

const line = { style: "1", color: "#f00" };

const computed = (config) => {
  const ctx = makeContext({ rows: 10, cols: 10 });
  ctx.config = config;
  ctx.luckysheetfile[0].config = config;
  return getBorderInfoComputeRange(ctx, 0, 9, 0, 9);
};

test("a cell has diagonals down and up, which move with it", () => {
  const value = { row_index: 1, col_index: 1, s: line, u: line };
  const cell = computed({ borderInfo: [{ rangeType: "cell", value }] })["1_1"];
  expect(cell.s).toEqual(line);
  expect(cell.u).toEqual(line);
  const moved = computed({ borderInfo: borderEntriesForCell(cell, 4, 5) });
  expect(moved["4_5"].s).toEqual(line);
  expect(moved["4_5"].u).toEqual(line);
});

test("table styles beyond the gallery have the accent they have in Excel", () => {
  expect(tableStyleNamed("TableStyleMedium9")).toBe(
    TABLE_STYLES.TableStyleMedium2
  );
  expect(tableStyleNamed("TableStyleLight21")).toBe(
    TABLE_STYLES.TableStyleLight7
  );
  expect(tableStyleNamed("Custom")).toBe(TABLE_STYLES.TableStyleMedium2);
});

test("a table without a style leaves its cells alone", () => {
  const format = tableCellFormatter({
    name: "T",
    style: "None",
    range: { row: [0, 2], column: [0, 1] },
    headerRow: true,
    bandedRows: true,
    columns: [{ name: "a" }, { name: "b" }],
  });
  expect(format(0, 0, { v: 1 })).toEqual({ v: 1 });
  expect(format(1, 0, { v: 1 })).toEqual({ v: 1 });
});
