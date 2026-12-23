import { makeContext, input as type, value } from "./helpers";
import { getCircularReferences } from "../../src/modules/formulaHelper";
import { isVolatileFormula } from "../../src/modules/dependencyGraph";
import { saveDefinedName } from "../../src/modules/names";
import { insertRowCol } from "../../src/modules/rowcol";

const input = (ctx, a1, text, id) => type(ctx, a1, String(text), id);
const circularColumns = (ctx) =>
  getCircularReferences(ctx)
    .map(({ c }) => c)
    .sort();

describe("formulas follow the cells they read", () => {
  test("references typed with their corners swapped", () => {
    const ctx = makeContext();
    input(ctx, "D1", "=SUM(B2:A1)");
    input(ctx, "D2", "=SUM(B:A)");
    input(ctx, "D3", "=SUM('My Sheet'!B2:A1)");
    input(ctx, "A1", 5);
    input(ctx, "A1", 7, "id_2");
    expect(value(ctx, "D1")).toBe(5);
    expect(value(ctx, "D2")).toBe(5);
    expect(value(ctx, "D3")).toBe(7);
  });

  test("sheet names in another letter case", () => {
    const ctx = makeContext();
    input(ctx, "A1", 1, "id_2");
    input(ctx, "D1", "='my sheet'!A1");
    input(ctx, "D2", "=SUM('MY SHEET'!A:A)");
    expect(value(ctx, "D1")).toBe(1);
    input(ctx, "A1", 5, "id_2");
    expect(value(ctx, "D1")).toBe(5);
    expect(value(ctx, "D2")).toBe(5);
  });

  test("a name for a whole column covers rows added later", () => {
    const ctx = makeContext();
    saveDefinedName(ctx, { name: "amounts", refersTo: "=$A:$A" });
    input(ctx, "B1", "=SUM(amounts)");
    insertRowCol(ctx, {
      type: "row",
      index: 11,
      count: 4,
      direction: "rightbottom",
      id: "id_1",
    });
    input(ctx, "A14", 7);
    expect(value(ctx, "B1")).toBe(7);
  });
});

describe("circular references", () => {
  test("every formula on a cycle is reported", () => {
    const ctx = makeContext();
    input(ctx, "B1", "=A1");
    input(ctx, "C1", "=A1");
    input(ctx, "D1", "=B1+C1");
    input(ctx, "E1", "=D1");
    input(ctx, "A1", "=D1");
    expect(circularColumns(ctx)).toEqual([0, 1, 2, 3]);
  });

  test("a formula reading a volatile one is not circular", () => {
    const ctx = makeContext();
    input(ctx, "B1", "=TODAY()");
    input(ctx, "A1", "=B1+1");
    expect(circularColumns(ctx)).toEqual([]);
  });

  test("a formula reading itself is", () => {
    const ctx = makeContext();
    input(ctx, "A1", "=A1+1");
    expect(circularColumns(ctx)).toEqual([0]);
  });
});

test("volatile functions are recognised with their file prefix", () => {
  expect(isVolatileFormula("=SUM(_xlfn.RANDARRAY(2))")).toBe(true);
  expect(isVolatileFormula("=my.NOW()")).toBe(false);
});

describe("#REF! in a formula is a value like any other", () => {
  test.each([
    ["=IFERROR(#REF!,1)", 1],
    ["=IF(TRUE,2,#REF!)", 2],
    ['=LEN("#REF!")', 5],
    ["=ISERROR(#REF!)", true],
    ["=SUM(#REF!)", "#REF!"],
    ["=#REF!A1", "#REF!"],
    ["=SUM(A5:#REF!)", "#REF!"],
  ])("%s", (formula, expected) => {
    const ctx = makeContext();
    input(ctx, "C1", formula);
    expect(value(ctx, "C1")).toBe(expected);
  });
});

test("a parenthesis in a text over several lines closes nothing", () => {
  const ctx = makeContext();
  input(ctx, "A1", '="a (\nb"');
  expect(value(ctx, "A1")).toBe("a (\nb");
  input(ctx, "A2", "=SUM(1,2");
  expect(value(ctx, "A2")).toBe(3);
});
