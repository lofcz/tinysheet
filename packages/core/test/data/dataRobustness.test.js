import { makeContext } from "../formula/helpers";
import { getSortRegion } from "../../src/modules/sort";
import { matchFilterOperator, wildcardRegExp } from "../../src/modules/filter";
import { inferFormulaFormat } from "../../src/modules/formatInference";
import {
  getDataVerificationListSource,
  validateCellData,
} from "../../src/modules/dataVerification";

function within(limit, run) {
  const started = performance.now();
  const result = run();
  expect(performance.now() - started).toBeLessThan(limit);
  return result;
}

test("the region around a cell of a tall block is found in linear time", () => {
  const rows = 100000;
  const data = Array.from({ length: rows }, (_, i) => [null, { v: i }, null]);
  expect(within(5000, () => getSortRegion(data, 5, 1))).toEqual({
    row: [0, rows - 1],
    column: [1, 1],
  });
});

test("a region grows around corners", () => {
  const x = { v: 1 };
  const data = [
    [x, null, null, null, null],
    [null, x, null, null, null],
    [null, x, x, null, x],
    [null, null, null, null, x],
  ];
  expect(getSortRegion(data, 2, 2)).toEqual({ row: [0, 2], column: [0, 2] });
  expect(getSortRegion(data, 3, 4)).toEqual({ row: [2, 3], column: [4, 4] });
});

test("a pattern of many stars does not backtrack", () => {
  const re = wildcardRegExp("a*".repeat(12) + "b", "full");
  expect(within(5000, () => re.test("a".repeat(2000)))).toBe(false);
  expect(wildcardRegExp("a*b?*d", "full").test("axxbcbd")).toBe(true);
  expect(wildcardRegExp("a*b*b", "full").test("ab")).toBe(false);
  expect(wildcardRegExp("**b*2~**", "any").test("xb12*")).toBe(true);
});

test("a very long sum has the format of its first term", () => {
  const lookup = () => ({ v: 1, ct: { fa: '"$"0.00', t: "n" } });
  const formula = "=" + Array(50000).fill("B1").join("+");
  expect(inferFormulaFormat(formula, lookup)).toBe('"$"0.00');
  const dates = () => ({ v: 1, ct: { fa: "yyyy-mm-dd", t: "d" } });
  expect(inferFormulaFormat("=A1-B1", dates)).toBeUndefined();
  expect(inferFormulaFormat("=A1-B1+C1", dates)).toBe("yyyy-mm-dd");
});

test("a list of many different items is read in linear time", () => {
  const ctx = makeContext();
  const rows = 60000;
  ctx.luckysheetfile[0].data = Array.from({ length: rows }, (_, i) => [
    { v: "item " + (i % (rows - 1)) },
  ]);
  const list = within(5000, () =>
    getDataVerificationListSource(ctx, "=A1:A" + rows)
  );
  expect(list.display).toHaveLength(rows - 1);
});

test("small numbers are compared as they are", () => {
  const ctx = makeContext();
  const valid = (type2, value1, v) =>
    validateCellData(ctx, { type: "number_decimal", type2, value1 }, v);
  expect(valid("moreThanThe", "0", 1e-10)).toBe(true);
  expect(valid("equal", "0", 1e-10)).toBe(false);
  expect(valid("equal", "0.3", 0.1 + 0.2)).toBe(true);
  expect(matchFilterOperator({ v: 1e-10 }, "equals", "0")).toBe(false);
  expect(matchFilterOperator({ v: 0.1 + 0.2 }, "equals", "0.3")).toBe(true);
});
