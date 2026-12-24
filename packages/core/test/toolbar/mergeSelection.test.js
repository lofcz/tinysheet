import { makeContext, input, cell, value, parseA1 } from "../formula/helpers";
import {
  handleMerge,
  toolbarItemClickHandler,
} from "../../src/modules/toolbar";
import { groupValuesRefresh } from "../../src/modules/formula";

const range = (from, to = from) => {
  const a = parseA1(from);
  const b = parseA1(to);
  return {
    row: [a.r, b.r],
    column: [a.c, b.c],
    row_focus: a.r,
    column_focus: a.c,
  };
};
const file = (ctx) => ctx.luckysheetfile[0];
const select = (ctx, ...ranges) => {
  ctx.luckysheet_select_save = ranges;
};
const merges = (ctx) => Object.keys(ctx.config.merge ?? {}).sort();

describe("merging cells", () => {
  test("keeps a value stored as a number", () => {
    ["merge-all", "merge-vertical", "merge-horizontal"].forEach((type) => {
      const ctx = makeContext();
      file(ctx).data[0][0] = { v: 5, m: "5" };
      select(ctx, range("A1", "B2"));
      handleMerge(ctx, type);
      expect(cell(ctx, "A1").v).toBe(5);
    });
  });

  test("of empty cells keeps their fill", () => {
    const ctx = makeContext();
    file(ctx).data[0][0] = { bg: "#ffff00" };
    select(ctx, range("A1", "B2"));
    handleMerge(ctx, "merge-all");
    expect(cell(ctx, "A1").bg).toBe("#ffff00");
  });

  test("merges a range that holds merged areas", () => {
    const ctx = makeContext();
    input(ctx, "B2", "7");
    select(ctx, range("B2", "C3"));
    handleMerge(ctx, "merge-all");
    select(ctx, range("A1", "D4"));
    handleMerge(ctx, "merge-all");
    expect(merges(ctx)).toEqual(["0_0"]);
    expect(cell(ctx, "A1").mc).toEqual({ r: 0, c: 0, rs: 4, cs: 4 });
    expect(cell(ctx, "C3").mc).toEqual({ r: 0, c: 0 });
    expect(value(ctx, "A1")).toBe(7);
    // the same command on a merged area splits it
    handleMerge(ctx, "merge-all");
    expect(merges(ctx)).toEqual([]);
    expect(cell(ctx, "C3")?.mc).toBeUndefined();
  });

  test("recalculates the formulas that read the lost cells", () => {
    const ctx = makeContext();
    input(ctx, "A1", "1");
    input(ctx, "A2", "2");
    input(ctx, "A3", "=A1+1");
    input(ctx, "D1", "=SUM(A1:A3)");
    expect(value(ctx, "D1")).toBe(5);
    select(ctx, range("A1", "A3"));
    handleMerge(ctx, "merge-all");
    groupValuesRefresh(ctx);
    expect(value(ctx, "D1")).toBe(1);
  });

  test("a formula that moves to the first cell is recalculated there", () => {
    const ctx = makeContext();
    input(ctx, "E1", "4");
    input(ctx, "A2", "=E1*2");
    select(ctx, range("A1", "A3"));
    handleMerge(ctx, "merge-all");
    input(ctx, "E1", "5");
    expect(cell(ctx, "A1").f).toBe("=E1*2");
    expect(value(ctx, "A1")).toBe(10);
  });

  test("splitting an area does not copy its note", () => {
    const ctx = makeContext();
    file(ctx).data[0][0] = { v: 1, bl: 1, ps: { value: "note" } };
    select(ctx, range("A1", "B1"));
    handleMerge(ctx, "merge-all");
    handleMerge(ctx, "merge-cancel");
    expect(cell(ctx, "A1").ps).toEqual({ value: "note" });
    expect(cell(ctx, "B1")).toEqual({ bl: 1 });
  });

  test("the toolbar item merges", () => {
    const ctx = makeContext();
    select(ctx, range("A1", "B2"));
    toolbarItemClickHandler("merge-all")(ctx);
    expect(merges(ctx)).toEqual(["0_0"]);
  });
});
