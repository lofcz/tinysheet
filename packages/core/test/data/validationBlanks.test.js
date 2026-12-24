import { input, makeContext } from "../formula/helpers";
import { validateCellData } from "../../src/modules/dataVerification";
import { saveDefinedName } from "../../src/modules/names";

// "Ignore blank" of Excel: Validation.IgnoreBlank in Microsoft's reference,
// for named lists contextures.com/xlDataVal08.html
const valid = (ctx, item, value) =>
  [true, false].map((ignoreBlank) =>
    validateCellData(ctx, { type2: "", ...item, ignoreBlank }, value, 0, 0)
  );

test("a bound in a blank cell allows everything", () => {
  const ctx = makeContext();
  const item = {
    type: "number_decimal",
    type2: "between",
    value1: "=B1",
    value2: "=B2",
  };
  input(ctx, "B1", "5");
  expect(valid(ctx, item, 3)).toEqual([true, false]);
  input(ctx, "B2", "8");
  expect(valid(ctx, item, 3)).toEqual([false, false]);
  expect(valid(ctx, item, 6)).toEqual([true, true]);
});

test("a formula with a blank cell too, not one with a range", () => {
  const ctx = makeContext();
  expect(valid(ctx, { type: "custom", value1: "=B1>5" }, 3)).toEqual([
    true,
    false,
  ]);
  const count = { type: "custom", value1: "=COUNTIF(B1:B9,1)=1" };
  expect(valid(ctx, count, 3)).toEqual([false, false]);
  const own = { type: "custom", value1: "=A1>5" };
  expect(valid(ctx, own, 3)).toEqual([false, false]);
});

test("a named list with a blank cell allows everything, a range does not", () => {
  const ctx = makeContext();
  input(ctx, "B1", "red");
  input(ctx, "B3", "blue");
  saveDefinedName(ctx, { name: "Colours", refersTo: "=Sheet1!$B$1:$B$3" });
  const named = { type: "dropdown", value1: "=Colours" };
  expect(valid(ctx, named, "green")).toEqual([true, false]);
  const range = { type: "dropdown", value1: "=$B$1:$B$3" };
  expect(valid(ctx, range, "green")).toEqual([false, false]);
  input(ctx, "B2", "white");
  expect(valid(ctx, named, "green")).toEqual([false, false]);
  expect(valid(ctx, named, "RED")).toEqual([true, true]);
});
