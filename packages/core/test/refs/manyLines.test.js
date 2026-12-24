import { makeContext } from "../formula/helpers";
import { makeHost } from "../editing/historyHarness";
import { insertRowCol } from "../../src/modules/rowcol";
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
