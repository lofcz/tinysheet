import { makeContext } from "../formula/helpers";
import { makeHost } from "../editing/historyHarness";
import { deleteRowCol, insertRowCol } from "../../src/modules/rowcol";
import { moveCellRange } from "../../src/modules/moveCells";
import {
  insertSparklines,
  sparklineGroupIdsInRanges,
  ungroupSparklines,
} from "../../src/modules/sparkline";
import { keptCells } from "../../src/modules/writeGuard";

test("hundreds of thousands of rows are inserted at once", () => {
  const ctx = makeContext({ rows: 4, cols: 2 });
  ctx.luckysheetfile[0].data[1][0] = { v: "last" };
  insertRowCol(ctx, {
    type: "row",
    index: 1,
    count: 300000,
    direction: "lefttop",
    id: "id_1",
  });
  const { data } = ctx.luckysheetfile[0];
  expect(data.length).toBe(300004);
  expect(data[300001][0]).toEqual({ v: "last" });
});

test("read-only cells of a large range are found in passing", () => {
  const host = makeHost({ rows: 1000, cols: 30 });
  host.act((d) => {
    d.luckysheetfile[0].config = {
      cellReadOnly: { "3_3": 1 },
      rowReadOnly: { 7: 1 },
      colReadOnly: { 9: 1 },
    };
    d.config = d.luckysheetfile[0].config;
  });
  let kept = 0;
  const start = performance.now();
  host.act((d) => {
    const isKept = keptCells(d, "id_1");
    for (let r = 0; r < 1000; r += 1) {
      for (let c = 0; c < 30; c += 1) if (isKept(r, c)) kept += 1;
    }
  });
  expect(kept).toBe(1 + 30 + 999);
  expect(performance.now() - start).toBeLessThan(1000);
});

test("rows and columns that are not there are not deleted", () => {
  const ctx = makeContext({ rows: 12, cols: 8 });
  const { data } = ctx.luckysheetfile[0];
  data[11][7] = { v: "last" };
  data[0][0] = { v: "first" };
  ["row", "column"].forEach((type) => {
    deleteRowCol(ctx, { type, start: 50, end: 60 });
    deleteRowCol(ctx, { type, start: -5, end: -2 });
  });
  insertRowCol(ctx, {
    type: "row",
    index: 1,
    count: -1,
    direction: "lefttop",
    id: "id_1",
  });
  expect([data.length, data[0].length]).toEqual([12, 8]);
  expect(data[11][7]).toEqual({ v: "last" });
  expect(data[0][0]).toEqual({ v: "first" });
});

test("thousands of single sparklines are found and moved", () => {
  const last = 5999;
  const host = makeHost({ rows: last + 1, cols: 6 });
  const cells = { row: [0, last], column: [5, 5] };
  host.act((d) => {
    insertSparklines(d, {
      type: "line",
      data: `A1:D${last + 1}`,
      location: `F1:F${last + 1}`,
    });
    ungroupSparklines(d, "id_1", [cells]);
  });
  const start = performance.now();
  expect(sparklineGroupIdsInRanges(host.ctx, "id_1", [cells])).toHaveLength(
    last + 1
  );
  host.act((d) =>
    moveCellRange(
      d,
      { sheetId: "id_1", range: cells },
      { sheetId: "id_2", row: 0, column: 5 }
    )
  );
  const [from, to] = host.ctx.luckysheetfile;
  expect(from.sparklineGroups).toBeUndefined();
  expect(to.sparklineGroups).toHaveLength(last + 1);
  expect(performance.now() - start).toBeLessThan(6000);
});
