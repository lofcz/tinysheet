// What Excel accepts as an argument: how many, references or values, ranges or
// single cells, and which of several wrong arguments it reports. The expected
// values were recorded in Excel 16 by XLibur (github.com/XLibur/XLibur,
// FormulaConformance/*.tsv and ImplicitIntersection/argument-contexts.tsv).
import Parser from "../../../../src/parser";
import { attachSheet, plain } from "./sheet-fixture.mjs";

describe(".parse() kinds of arguments", () => {
  let parser;

  beforeEach(() => {
    parser = new Parser();
    attachSheet(parser);
  });

  const value = (formula) => {
    const { error, result } = parser.parse(formula);

    return error === null ? plain(result) : error;
  };
  const check = (cases) =>
    Object.keys(cases).forEach((formula) => {
      expect([formula, value(formula)]).toEqual([formula, cases[formula]]);
    });

  it("refuses more arguments than a function has", () => {
    check({
      "INT(1,2)": "#VALUE!",
      'TRIM(" a "," b ")': "#VALUE!",
      "IF(TRUE,1,2,3)": "#VALUE!",
      'IF(FALSE,"y",,)': "#VALUE!",
      "IFERROR(1,2,3)": "#VALUE!",
      "ISNUMBER(1,2)": "#VALUE!",
      "PI(1)": "#VALUE!",
      "ACCRINTM(39448,39614,0.1)": "#VALUE!",
      "ROUND(1.26,1)": 1.3,
      "XLOOKUP(2,{1,2},{3,4},,0,1)": 4,
    });
    parser.setFunction("INT", (params) => params.length);
    expect(value("INT(1,2)")).toBe(2);
  });

  it("refuses values where only references are taken", () => {
    check({
      "COUNTIF({1,2},1)": [["#VALUE!", "#VALUE!"]],
      "COUNTIF(5,1)": "#VALUE!",
      "COUNTIF(LET(r,{1},r),1)": "#VALUE!",
      "COUNTIF(LET(r,A1:A3,r),1)": 1,
      "COUNTIFS(A1:A3,1,{1;2},1)": [["#VALUE!"], ["#VALUE!"]],
      'SUMIF(A1:A5,">2",{1;2})': [["#VALUE!"], ["#VALUE!"]],
      "SUMIFS(A1:A2,A1:A2+0,1)": [["#VALUE!"], ["#VALUE!"]],
      "COUNTBLANK({1})": "#VALUE!",
      "RANK(1,LET(r,{1},r))": "#VALUE!",
      "SUBTOTAL(9,LET(r,5,r))": "#VALUE!",
      "SUBTOTAL(9,{1})": "#VALUE!",
      "SUBTOTAL(9,A1:A3)": 6,
      "AGGREGATE(9,6,{1})": "#VALUE!",
      "AGGREGATE(9,6,A1:A3,5)": "#VALUE!",
      "AGGREGATE(9,6,#N/A)": "#N/A",
      "AGGREGATE(9,6,A1:A3)": 6,
      "AGGREGATE(14,6,{1,2},1)": 2,
      "AGGREGATE(14,6,A1:A3/(A1:A3>1),1)": 3,
    });
    // a host may answer a name with the values of its range
    parser.setVariable("sales", [[1], [2]]);
    expect(value("COUNTIF(sales,1)")).toBe(1);
  });

  it("is #VALUE! for a range where a ToolPak function takes one value", () => {
    check({
      "EDATE(A1:A2,1)": "#VALUE!",
      "EDATE(IF(TRUE,A1:A2),1)": "#VALUE!",
      "EDATE(LET(r,A1:A2,r),1)": "#VALUE!",
      "EDATE(A1:A1,1)": 32,
      "EDATE({1;2},1)": [[32], [33]],
      "EDATE(A1:A2+0,1)": [[32], [33]],
      "YEARFRAC(A1:A2,400)": "#VALUE!",
      "SUM(EDATE(A1:A2,1))": "#VALUE!",
      "WORKDAY(1,2,A1:A2)": 4,
      // the other functions are called for every cell
      "ABS(A1:A2)": [[1], [2]],
    });
  });

  it("gives errors to the functions that report another argument first", () => {
    const seen = [];
    const { yy } = parser.parser;
    const { callFunction } = yy;

    yy.callFunction = (name, params, refs) => {
      seen.push([name, ...plain(params)]);

      return callFunction(name, params, refs);
    };
    value("EDATE(TRUE,NA())");
    value("EDATE(A1:A2,1/0)");
    value("COUNTIF(A1:A2,1/0)");
    value("ROUND(1/0,NA())");
    expect(seen.filter(([name]) => name !== "NA")).toEqual([
      ["EDATE", true, "#N/A"],
      ["EDATE", "#VALUE!", "#DIV/0!"],
      ["COUNTIF", [[1], [2]], "#DIV/0!"],
    ]);
  });

  it("adds as many cells as the range of SUMIF has", () => {
    // Microsoft's article on SUMIF: the cells added start at the first cell
    // of sum_range and have the size and shape of range.
    check({
      'SUMIF(A1:A5,">2",A1:A3)': 12,
      'SUMIF(A1:A5,">2",A1)': 12,
      'SUMIF(A1:A2,">0",A1:A5)': 3,
      'AVERAGEIF(A1:A5,">2",A1)': 4,
    });
    expect(parser.getReferences("SUMIF(A1:A5,1,C2)")).toContainEqual({
      sheetName: null,
      startRow: 1,
      startColumn: 2,
      endRow: 5,
      endColumn: 2,
    });
  });

  it("reads blank cells as null, never as a missing element", () => {
    const seen = [];

    parser.setFunction("ARGS", (params) => seen.push(...params));
    parser.on("callRangeValue", (_start, _end, _options, done) =>
      done([[1, undefined], new Array(2)])
    );
    parser.parse("ARGS(A1:B2)");
    expect(seen).toEqual([
      [
        [1, null],
        [null, null],
      ],
    ]);
  });
});
