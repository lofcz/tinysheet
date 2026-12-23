import { Parser } from "../../../../src";

const parser = new Parser();
const column = (count, value) =>
  Array.from({ length: count }, (_, i) => [value(i)]);

parser.setVariable(
  "MANY_",
  column(200000, (i) => i)
);
parser.setVariable(
  "TABLE_",
  [["id", "size"]].concat(column(200000, (i) => i).map(([i]) => [i, -i]))
);
parser.setVariable("EVERY_", [["id"], [">=0"]]);
parser.setVariable(
  "KEY_",
  column(10000, (i) => i)
);
parser.setVariable(
  "GROUP_",
  column(10000, (i) => i % 50)
);

function valueOf(formula) {
  const { error, result } = parser.parse(formula);
  return error || result;
}

describe("array functions on large ranges", () => {
  it.each([
    ['DMAX(TABLE_,"id",EVERY_)', 199999],
    ['DMIN(TABLE_,"size",EVERY_)', -199999],
    ["ROWS(PIVOTBY(KEY_,GROUP_,KEY_,SUM))", 10002],
    ["ROWS(PIVOTBY(KEY_,GROUP_,KEY_,PERCENTOF))", 10002],
    ["ROWS(PIVOTBY(KEY_,GROUP_,KEY_,PERCENTOF,,,,,,,1))", 10002],
    ["PIVOTBY(KEY_,KEY_,KEY_,SUM)", "#NUM!"],
    ["ROWS(GROUPBY(KEY_,KEY_,PERCENTOF))", 10001],
  ])("%s", (formula, expected) => {
    const started = Date.now();
    expect(valueOf(formula)).toBe(expected);
    expect(Date.now() - started).toBeLessThan(5000);
  });
});
