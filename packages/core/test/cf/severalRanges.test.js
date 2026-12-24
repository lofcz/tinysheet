import { column, highlight, makeContext, marked, rules } from "./helpers";
import {
  formatSqref,
  parseSqref,
  shiftCFFormula,
  subtractCFRules,
} from "../../src/modules/ConditionFormat";

const RULE = highlight("formula", "A5:A6,A2:A3", ["=A2>10"]);

test("the row above the first one is the last row of the sheet", () => {
  const ctx = makeContext();
  column(ctx, "A1", [1, 2, 2, 3, 3]);
  // =A1=A0, the way Excel stores it for A1
  rules(ctx, [highlight("formula", "A1:A5", ["=A1=A1048576"])]);
  expect(marked(ctx)).toEqual(["A3", "A5"]);
  expect(shiftCFFormula("SUM(XFD:XFD)+$A1+Sheet2!A1048576", 1, 1)).toBe(
    "SUM(A:A)+$A2+Sheet2!B1"
  );
});

test("formulas are written for the top left cell of all ranges", () => {
  const ctx = makeContext();
  column(ctx, "A1", [99, 5, 20, 99, 30, 5]);
  rules(ctx, [RULE]);
  expect(marked(ctx)).toEqual(["A3", "A5"]);
});

test("and rewritten when that cell leaves the rule", () => {
  const [rest] = subtractCFRules([RULE], parseSqref("A2"));
  expect([formatSqref(rest.cellrange), rest.conditionValue]).toEqual([
    "A5:A6,A3",
    ["=A3>10"],
  ]);
  const [same] = subtractCFRules([RULE], parseSqref("A5"));
  expect([formatSqref(same.cellrange), same.conditionValue]).toEqual([
    "A6,A2:A3",
    ["=A2>10"],
  ]);
});
