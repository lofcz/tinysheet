import { makeContext, input, cell, value } from "../formula/helpers";
import { select } from "../clipboard/helpers";
import { sortSelection, sortRange } from "../../src/modules/sort";
import { applyTextToColumns } from "../../src/modules/splitColumn";
import { insertSparklines } from "../../src/modules/sparkline";
import { advancedFilter } from "../../src/modules/advancedFilter";
import { flashFill } from "../../src/modules/flashFill";

function sheet(config = {}) {
  const ctx = makeContext();
  ctx.luckysheetCellUpdate = [];
  ctx.config = config;
  ctx.luckysheetfile[0].config = config;
  return ctx;
}
const column = (ctx, name, rows) =>
  rows.map((r) => value(ctx, `${name}${r}`) ?? null);

describe.each([
  ["row", { rowReadOnly: { 1: 1 } }],
  ["column", { colReadOnly: { 0: 1 } }],
  ["cell", { cellReadOnly: { "1_0": 1 } }],
])("a read-only %s", (_name, config) => {
  test("is not sorted, and the user is told", () => {
    const ctx = sheet(config);
    [1, 2, 3].forEach((v, i) => input(ctx, `A${i + 1}`, `${v}`));
    select(ctx, "A1", "A3");
    sortSelection(ctx, false);
    expect(column(ctx, "A", [1, 2, 3])).toEqual(["1", "2", "3"].map(Number));
    expect(ctx.warnDialog).toBeTruthy();
    // elsewhere sorting goes on
    [1, 2].forEach((v, i) => input(ctx, `C${i + 5}`, `${v}`));
    sortRange(ctx, {
      range: { row: [4, 5], column: [2, 2] },
      levels: [{ index: 2, order: "desc" }],
    });
    expect(column(ctx, "C", [5, 6])).toEqual([2, 1]);
  });

  test("takes no split text", () => {
    const ctx = sheet(config);
    ctx.luckysheetfile[0].data[0][2] = { v: "a,b", m: "a,b" };
    ctx.luckysheetfile[0].data[1][2] = { v: "c,d", m: "c,d" };
    const split = (destination) =>
      applyTextToColumns(
        ctx,
        { row: [0, 1], column: [2, 2] },
        { mode: "delimited", delimiters: { comma: true }, destination }
      );
    split({ r: 0, c: 0 });
    expect(column(ctx, "A", [1, 2])).toEqual([null, null]);
    expect(ctx.warnDialog).toBeTruthy();
    split({ r: 4, c: 4 });
    expect(column(ctx, "E", [5, 6])).toEqual(["a", "c"]);
  });

  test("takes no sparkline", () => {
    const ctx = sheet(config);
    expect(
      insertSparklines(ctx, { type: "line", data: "D1:F1", location: "A2" })
    ).toEqual({ error: "location" });
    expect(ctx.luckysheetfile[0].sparklineGroups).toBeUndefined();
    expect(
      insertSparklines(ctx, { type: "line", data: "D1:F1", location: "C5" })
        .group
    ).toBeDefined();
  });

  test("takes no copy of a filtered list", () => {
    const ctx = sheet(config);
    ["h", "a", "b"].forEach((v, i) => input(ctx, `D${i + 1}`, v));
    const res = advancedFilter(ctx, {
      list: { row: [0, 2], column: [3, 3] },
      criteria: null,
      action: "copy",
      copyTo: { row: [0, 0], column: [0, 0] },
      unique: false,
    });
    expect(res.error).toBe("readOnly");
    expect(column(ctx, "A", [1, 2, 3])).toEqual([null, null, null]);
  });

  test("is not filled by Flash Fill", () => {
    const ctx = sheet(config);
    ["Ann Lee", "Bob Ray", "Cid Fox"].forEach((v, i) =>
      input(ctx, `B${i + 1}`, v)
    );
    input(ctx, "A1", "Ann");
    select(ctx, "A1");
    flashFill(ctx);
    expect(column(ctx, "A", [1, 2, 3])).toEqual(["Ann", null, null]);
  });
});

test("Flash Fill leaves the locked cells of a protected sheet", () => {
  const ctx = sheet({ authority: { sheet: 1 } });
  ["Ann Lee", "Bob Ray"].forEach((v, i) => {
    ctx.luckysheetfile[0].data[i][1] = { v, m: v };
  });
  ctx.luckysheetfile[0].data[0][0] = { v: "Ann", m: "Ann" };
  select(ctx, "A1");
  flashFill(ctx);
  expect(cell(ctx, "A2")).toBeFalsy();
});
