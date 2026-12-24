import { makeContext, parseA1 } from "../formula/helpers";
import { moveCellRange } from "../../src/modules/moveCells";

const range = (from, to = from) => {
  const a = parseA1(from);
  const b = parseA1(to);
  return { row: [a.r, b.r], column: [a.c, b.c] };
};
const rule = (where, formula) => ({
  type: "default",
  conditionName: "formula",
  conditionValue: [formula],
  cellrange: [where],
  format: { cellColor: "#f00" },
});
const move = (ctx, from, to, target, sheetId = "id_1") => {
  const { r, c } = parseA1(target);
  moveCellRange(
    ctx,
    { sheetId: "id_1", range: range(from, to) },
    { sheetId, row: r, column: c }
  );
};
const rules = (ctx, sheet = 0) =>
  (ctx.luckysheetfile[sheet].luckysheet_conditionformat_save ?? []).map((x) => [
    ...(x.conditionValue ?? []),
    ...x.cellrange,
  ]);
const withRules = (...list) => {
  const ctx = makeContext();
  ctx.luckysheetfile[0].luckysheet_conditionformat_save = list;
  return ctx;
};

// Excel, "Move or copy cells": moved formulas keep the cells they refer to,
// and references to moved cells follow them.
describe("conditional formats of moved cells", () => {
  test("go on reading the cells that stay", () => {
    const ctx = withRules(rule(range("A1", "A4"), "=B1>5"));
    move(ctx, "A3", "A4", "D7");
    expect(rules(ctx)).toEqual([
      ["=B1>5", range("A1", "A2")],
      ["=B3>5", range("D7", "D8")],
    ]);
  });

  test("follow the cells that move along", () => {
    const ctx = withRules(rule(range("A1", "A4"), "=A1>$B$1"));
    move(ctx, "A1", "A4", "C2");
    expect(rules(ctx)).toEqual([["=C2>$B$1", range("C2", "C5")]]);
  });

  test("are written for the first cell that stays", () => {
    const ctx = withRules(rule(range("A1", "A4"), "=B1>5"));
    move(ctx, "A1", "A1", "D7");
    expect(rules(ctx)).toEqual([
      ["=B2>5", range("A2", "A4")],
      ["=B1>5", range("D7")],
    ]);
  });

  test("name their sheet on another one", () => {
    const ctx = withRules(rule(range("A1", "A2"), "=B1>5"));
    move(ctx, "A1", "A2", "C1", "id_2");
    expect(rules(ctx)).toEqual([]);
    expect(rules(ctx, 1)).toEqual([["=Sheet1!B1>5", range("C1", "C2")]]);
  });

  test("replace those of the target", () => {
    const ctx = withRules(rule(range("C1", "C4"), "=C1=1"));
    move(ctx, "A1", "A2", "C1");
    expect(rules(ctx)).toEqual([["=C3=1", range("C3", "C4")]]);
  });

  test("a colour scale stays one rule", () => {
    const scale = { type: "colorGradation", cellrange: [range("A1", "A4")] };
    const ctx = withRules(scale);
    move(ctx, "A3", "A4", "D7");
    expect(rules(ctx)).toEqual([[range("A1", "A2"), range("D7", "D8")]]);
  });
});
