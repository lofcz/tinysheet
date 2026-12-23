import { Parser } from "../../../src";

const parser = new Parser();
const column = (count, value) =>
  Array.from({ length: count }, (_, i) => [value(i)]);

parser.setVariable(
  "ROWS_",
  column(100000, (i) => i)
);
parser.setVariable(
  "MISSING_",
  column(100000, (i) => i + 0.5)
);
parser.setVariable(
  "LONG_",
  column(200, () => "a".repeat(200))
);

function valueOf(formula) {
  const { error, result } = parser.parse(formula);
  return error || result;
}

function quickly(formula) {
  const started = Date.now();
  const value = valueOf(formula);
  expect(Date.now() - started).toBeLessThan(5000);
  return value;
}

describe("lookup searches", () => {
  it.each([
    'XLOOKUP("*a*a*a*a*a*a*b",LONG_,LONG_,,2)',
    'XMATCH("*a*a*a*a*a*a*b",LONG_,2)',
    'MATCH("*a*a*a*a*a*a*b",LONG_,0)',
    'VLOOKUP("*a*a*a*a*a*a*b",LONG_,1,FALSE)',
  ])("%s has no costly wildcard pattern", (formula) => {
    expect(quickly(formula)).toBe("#N/A");
  });

  it.each([
    ["SUM(MATCH(ROWS_,ROWS_,1))", 5000050000],
    ["SUM(XMATCH(ROWS_,ROWS_,0,2))", 5000050000],
    ["SUM(XMATCH(MISSING_,ROWS_,-1))", 5000050000],
    ["SUM(IFNA(MATCH(MISSING_,ROWS_,0),1))", 100000],
    ["SUM(VLOOKUP(ROWS_,ROWS_,1,TRUE))", 4999950000],
    ["SUM(LOOKUP(ROWS_,ROWS_))", 4999950000],
  ])("%s looks a whole column up", (formula, expected) => {
    expect(quickly(formula)).toBe(expected);
  });

  it("finds the same positions one by one and as an array", () => {
    parser.setVariable("DATA_", [
      [3],
      ["b"],
      [1],
      ["B"],
      [3],
      [7],
      [true],
      [1],
    ]);
    const values = [3, 1, 2, 5, 8, 0, '"b"', '"a"', '"c"', "TRUE"];
    [0, -1, 1].forEach((match) => {
      [1, -1].forEach((search) => {
        const all = valueOf(
          `IFNA(XMATCH({${values.join(";")}},DATA_,${match},${search}),"none")`
        );
        values.forEach((value, i) => {
          expect(all[i][0]).toBe(
            valueOf(`IFNA(XMATCH(${value},DATA_,${match},${search}),"none")`)
          );
        });
      });
    });
  });

  // Values recorded from Excel 16.
  it.each([
    ['XMATCH("a.",{"c","ab"},3)', 2],
    ['XMATCH("A.",{"c","ab"},3)', "#N/A"],
    ['XMATCH("a",{"a","ba"},3,-1)', 2],
    ['XMATCH(5,{"x",15},3)', 2],
    ['XMATCH("a",{"ba","a"},3,2)', "#VALUE!"],
    ['XLOOKUP("z",{"c","ab"},{1,2},"nf",3)', "nf"],
    ["XMATCH(5,{5,6},3.9)", 1],
    ["XMATCH(5,{5,6},-1.5)", "#VALUE!"],
    ["XMATCH(5,{5,6},0,-0.5)", 1],
    ["XMATCH(5,{5,6},1,-2)", 1],
    ["INDEX(HLOOKUP(2,{1,2,3;4,5,6},2,{1,2,3}),1)", 5],
    ["COLUMNS(WRAPROWS({1,2,3},5))", 3],
    ["ROWS(WRAPCOLS({1,2,3},1048577))", 3],
    ["WRAPROWS({1,2,3},2147483648)", "#NUM!"],
  ])("%s", (formula, expected) => {
    expect(quickly(formula)).toBe(expected);
  });
});
