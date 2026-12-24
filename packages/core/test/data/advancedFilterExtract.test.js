import { makeContext, input, cell, values } from "../formula/helpers";
import { advancedFilter } from "../../src/modules/advancedFilter";

const copyTo = { row: [0, 0], column: [3, 3] };
const column = (ctx, from, to) => values(ctx, from, to).map(([v]) => v);

describe("the extract of an Advanced Filter", () => {
  test("of a spilled list holds plain values", () => {
    const ctx = makeContext();
    input(ctx, "A1", "h");
    input(ctx, "A2", "=SEQUENCE(4)");
    const list = { row: [0, 4], column: [0, 0] };
    advancedFilter(ctx, { list, action: "copy", copyTo });
    input(ctx, "F1", "1");
    expect(column(ctx, "D1", "D5")).toEqual(["h", 1, 2, 3, 4]);
    input(ctx, "D2", "9");
    expect(column(ctx, "D1", "D5")).toEqual(["h", 9, 2, 3, 4]);
    expect(column(ctx, "A2", "A5")).toEqual([1, 2, 3, 4]);
  });

  test("replaces formulas and leaves merged cells merged", () => {
    const ctx = makeContext();
    ["h", "a", "b"].forEach((v, i) => input(ctx, `A${i + 1}`, v));
    input(ctx, "D2", "=1+1");
    input(ctx, "D6", "old");
    const merge = { r: 5, c: 3, rs: 2, cs: 1 };
    cell(ctx, "D6").mc = merge;
    ctx.luckysheetfile[0].data[6][3] = { mc: { r: 5, c: 3 } };
    ctx.config = { merge: { "5_3": merge } };
    ctx.luckysheetfile[0].config = ctx.config;
    const list = { row: [0, 2], column: [0, 0] };
    advancedFilter(ctx, { list, action: "copy", copyTo });
    input(ctx, "F1", "1");
    expect(column(ctx, "D1", "D6")).toEqual(["h", "a", "b", ...Array(3)]);
    expect(cell(ctx, "D6").mc).toEqual(merge);
    expect(
      ctx.luckysheetfile[0].calcChain?.some(({ r, c }) => r === 1 && c === 3)
    ).toBeFalsy();
  });
});
