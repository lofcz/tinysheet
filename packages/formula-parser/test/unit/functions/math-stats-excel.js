import Parser from "../../../src/parser";

const evaluate = (formula, cells = {}) => {
  const parser = new Parser();
  Object.keys(cells).forEach((name) => parser.setVariable(name, cells[name]));
  const { error, result } = parser.parse(formula);
  return error || result;
};

describe("math functions at the edges of a double", () => {
  // Recorded from Excel 16.
  it.each([
    ["MOD(0.3,0.1)>0.09", true],
    ["MOD(-10,3)", 2],
    ["MOD(10,-3)", -2],
    ["MOD(1E15,7)", "#NUM!"],
    ["MOD(3,1E-20)", "#NUM!"],
    ["ROUND(2.5,400)", 2.5],
    ["ROUNDUP(9E307,2)", 9e307],
    ["ROUNDDOWN(2.345,1000000)", 2.345],
    ["MEDIAN(9E307,9E307)", 9e307],
    ["CEILING(9E307,1)", 9e307],
    ['ROUND("",2)', "#VALUE!"],
    ["MROUND(TRUE,3)", "#VALUE!"],
    ["MROUND(,3)", "#N/A"],
  ])("%s", (formula, expected) => {
    expect(evaluate(formula)).toBe(expected);
  });

  it("MOD keeps the remainder of large whole numbers", () => {
    expect(evaluate("MOD(1000000000001,3)")).toBe(2);
    expect(evaluate("MOD(123456789012.5,1)")).toBe(0.5);
  });

  it("rounding leaves whole numbers beyond 15 digits alone", () => {
    expect(evaluate("ROUND(2^53,0)")).toBe(2 ** 53);
    expect(evaluate("CEILING(2^53,1)")).toBe(2 ** 53);
    expect(evaluate("ROUND(450359962737049.7,1)")).toBe(450359962737049.7);
  });

  it("SUM and AVERAGE take a cancelled last addition for 0", () => {
    const cells = { a: [[2]], b: [[-1.9999999999999984]] };
    expect(evaluate("SUM(a,b)", cells)).toBe(0);
    expect(evaluate("AVERAGE(a,b)", cells)).toBe(0);
    expect(evaluate("SUM(1,1E-20)")).toBe(1);
  });
});

describe("criteria", () => {
  // Recorded from Excel 16.
  it("without a wildcard keep a tilde", () => {
    const cells = { r: [["a~b"], ["a~~b"], ["ab"]] };
    expect(evaluate('COUNTIF(r,"a~b")', cells)).toBe(1);
    expect(evaluate('COUNTIF(r,"a~~b")', cells)).toBe(1);
    expect(evaluate('COUNTIF(r,"*~b")', cells)).toBe(3);
    expect(evaluate('COUNTIF(r,"a~~*b")', cells)).toBe(2);
  });

  it("compare numbers by 15 digits", () => {
    const cells = { r: [[0.8333333333333335]] };
    expect(evaluate("COUNTIF(r,0.833333333333333)", cells)).toBe(1);
    expect(evaluate('COUNTIF(r,"<=0.833333333333333")', cells)).toBe(1);
    expect(evaluate('COUNTIF(r,">0.833333333333333")', cells)).toBe(0);
  });
});
