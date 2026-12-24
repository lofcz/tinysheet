// Elements of arrays: missing values, cells handed to a LAMBDA and arrays of
// one element. The expected values were recorded in Excel 16 by XLibur
// (github.com/XLibur/XLibur, FormulaConformance/strict-numeric.tsv and
// text.tsv, issues 1295, 1296, 1319, 1337 and 1405) unless noted.
import Parser from "../../../../src/parser";
import { attachSheet, plain } from "./sheet-fixture.mjs";

describe(".parse() elements of arrays", () => {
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

  it("keeps a missing result of a LAMBDA missing", () => {
    check({
      "ISOMITTED(@MAP({1,2},LAMBDA(x,IF(x=1,,x))))": true,
      "ISBLANK(@MAP({1,2},LAMBDA(x,IF(x=1,,x))))": true,
      "MAP(MAP(1,LAMBDA(x,IF(TRUE,,1))),LAMBDA(y,ISOMITTED(y)))": [[true]],
      "ISOMITTED(@MAP(1,LAMBDA(x,IF(TRUE,,1))))": true,
      "ISOMITTED(REDUCE(1,1,LAMBDA(a,x,IF(TRUE,,1))))": true,
      "SCAN(1,{1,2},LAMBDA(a,x,IF(x=1,,ISOMITTED(a))))": [[0, true]],
      'MAP(1,LAMBDA(x,IF(TRUE,,1)))&"x"': [["x"]],
      "COUNTA(MAP({1,2},LAMBDA(x,IF(x=1,,x))))": 2,
      // an empty element shows as 0
      "MAP({1,2},LAMBDA(x,IF(x=1,,x)))": [[0, 2]],
    });
  });

  it("needs an array where one is taken apart", () => {
    check({
      "MAP(,LAMBDA(v,1))": "#VALUE!",
      "MAP(1,IF(TRUE,,1),LAMBDA(a,b,a))": "#VALUE!",
      "MAP(1,2,LAMBDA(a,b,a+b))": "#VALUE!",
      "MAP(1,{2},LAMBDA(a,b,a+b))": [[3]],
      "MAP(NA(),1)": "#N/A",
      "MAP(1,NA())": "#VALUE!",
      "BYROW(NA(),1)": "#N/A",
      "BYROW(1,NA())": "#VALUE!",
      "BYROW(IF(TRUE,,1),LAMBDA(r,1))": "#VALUE!",
      "SCAN(0,,LAMBDA(a,v,1))": "#VALUE!",
      "REDUCE(NA(),1,LAMBDA(a,v,1))": 1,
      "TAKE(,1)": "#VALUE!",
      "VSTACK(1,IF(TRUE,,1))": "#VALUE!",
      "FILTER(5,IF(TRUE,,1))": "#VALUE!",
      "XLOOKUP(5,,7)": "#VALUE!",
      "LOOKUP(1,1,IF(TRUE,,1))": "#VALUE!",
    });
  });

  it("hands the cells of a range to a LAMBDA", () => {
    check({
      "MAP(C2,LAMBDA(a,1))": [[1]],
      "MAP(A2:A3,LAMBDA(v,ISREF(v)))": [[true], [true]],
      "BYROW(A2:B3,LAMBDA(r,ROW(r)))": [[2], [3]],
      "BYCOL(A2:B3,LAMBDA(c,COLUMN(c)))": [[1, 2]],
      "BYROW(A2:B3,LAMBDA(r,SUM(r)))": [[2], [3]],
      "BYROW(A1:A2,LAMBDA(r,SUM(r:A3)))": [[6], [5]],
      "ISREF(REDUCE(,A1:A2,LAMBDA(a,x,a)))": true,
      "REDUCE(,A1:A2,LAMBDA(a,x,ISREF(a)))": true,
      "BYROW({1,2;3,4},LAMBDA(r,ISREF(r)))": [[false], [false]],
    });
  });

  it("calls functions given by name with several arguments", () => {
    check({
      "REDUCE(,{5,2},SUM)": 7,
      "INDEX(SCAN(,{5,2},SUM),2)": 7,
      "MAP({1,5},{3,4},MAX)": [[3, 5]],
      "LET(f,ROUND,f(1.26,1))": 1.3,
      "LET(f,INT,f(1,2))": "#VALUE!",
      "BYROW(A1:B2,COUNTA)": [[2], [2]],
    });
  });

  it("keeps an array of one element an array", () => {
    // SUM reads logicals and text in an array as no numbers.
    check({
      'SUM(LEFT({"ab"},1))': 0,
      'SUM(ISTEXT({"a"}))': 0,
      "SUM(ABS({-1})>0)": 0,
      "SUM(SORT({TRUE}))": 0,
      'ISTEXT({"a"})': true,
      "ABS({-1})": 1,
      "SORT({5})": 5,
    });
  });

  it("counts the blank elements of a computed array", () => {
    // Issue 1327: COUNTA(HSTACK(A1,B1)) with A1 empty is 2.
    check({
      "COUNTA(C1:C2)": 1,
      "COUNTA(HSTACK(C1,A1))": 2,
      "COUNTA(CHOOSECOLS(C1:C2,1))": 2,
    });
  });
});
