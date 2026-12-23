import { Parser } from "../../../src";

const parser = new Parser();
parser.on("callCellValue", (cell, options, done) => done(null));

function valueOf(formula) {
  const { error, result } = parser.parse(formula);
  return error || result;
}

// Values recorded from Excel 16.
describe("REDUCE and SCAN without an initial value", () => {
  it.each([
    ["REDUCE(,{5,2},LAMBDA(a,x,a+1))", 6],
    ['REDUCE(,{"a","b"},LAMBDA(a,x,a&"-"&x))', "a-b"],
    ["REDUCE(,{#N/A},LAMBDA(a,x,1))", "#N/A"],
    ["REDUCE(,{5,2;3,4},LAMBDA(a,x,a+1))", 8],
    ["INDEX(SCAN(,{5,2;3,4},LAMBDA(a,x,a+1)),2,2)", 8],
    ["INDEX(SCAN(,{#N/A,2},LAMBDA(a,x,x)),2)", 2],
  ])("%s starts from the first element", (formula, expected) => {
    expect(valueOf(formula)).toBe(expected);
  });

  it("reads an empty cell as a blank initial value", () => {
    expect(valueOf("REDUCE(A1,{5,2},LAMBDA(a,x,a+1))")).toBe(2);
  });
});
