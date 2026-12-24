import { input, makeContext } from "../formula/helpers";
import { setConditionRules } from "../../src/modules/ConditionFormat";
import { setNumberSeparators } from "../../src/modules/format";

const texts = { conditionValueCanOnly: "value", onlySingleCell: "one cell" };

function apply(rules) {
  const ctx = makeContext();
  input(ctx, "B1", "7");
  input(ctx, "B2", "9");
  ctx.luckysheet_select_save = [{ row: [0, 3], column: [0, 0] }];
  setConditionRules(ctx, {}, {}, texts, {
    textColor: { check: false },
    cellColor: { check: true, color: "#ff0000" },
    ...rules,
  });
  return {
    warning: ctx.warnDialog,
    rule: ctx.luckysheetfile[0].luckysheet_conditionformat_save?.[0],
  };
}

afterEach(() => setNumberSeparators());

test("a cell gives its value, typed numbers are read as in a cell", () => {
  expect(
    apply({ rulesType: "greaterThan", rulesValue: "B1" }).rule
  ).toMatchObject({
    conditionValue: [7],
    conditionRange: [{ row: [0, 0], column: [1, 1] }],
  });
  setNumberSeparators({ decimal: ",", group: "\u00a0" });
  expect(
    apply({ rulesType: "greaterThan", rulesValue: "1,5" }).rule.conditionValue
  ).toEqual([1.5]);
});

test("between takes two cells or values", () => {
  expect(
    apply({
      rulesType: "between",
      betweenValue: { value1: "B1", value2: "9" },
    }).rule.conditionValue
  ).toEqual([7, 9]);
});

test("a range is refused", () => {
  const { warning, rule } = apply({
    rulesType: "greaterThan",
    rulesValue: "B1:B2",
  });
  expect(warning).toBe("one cell");
  expect(rule).toBeUndefined();
});

test("ranks are numbers from 1 to 1000", () => {
  expect(
    apply({ rulesType: "top10", projectValue: 10 }).rule.conditionValue
  ).toEqual([10]);
  expect(apply({ rulesType: "top10", projectValue: "0" }).rule).toBeUndefined();
});
