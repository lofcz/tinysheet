// LET, LAMBDA, references and empty arguments as Excel 16 evaluates them. The
// expected values were recorded in Excel by the formula conformance corpus of
// XLibur (github.com/XLibur/XLibur, FormulaConformance/*.tsv).
import Parser from "../../../../src/parser";
import { attachSheet, plain } from "./sheet-fixture.mjs";

describe(".parse() empty arguments and references", () => {
  let parser;

  beforeEach(() => {
    parser = new Parser();
    attachSheet(parser);
  });

  const value = (formula, options) => {
    const { error, result } = parser.parse(formula, options);

    return error === null ? plain(result) : error;
  };
  const check = (cases) =>
    Object.keys(cases).forEach((formula) => {
      expect([formula, value(formula)]).toEqual([formula, cases[formula]]);
    });

  it("reads an empty argument of an aggregate as 0", () => {
    check({
      "AVERAGE(1,,3)": 4 / 3,
      "AVERAGE(,)": 0,
      "SUM(,)": 0,
      "COUNT(IF(TRUE,,1))": 1,
      "MAX(IF(TRUE,,1),-4)": 0,
      "AND(,TRUE)": false,
      "AND(IF(TRUE,,1),TRUE)": false,
      "PRODUCT(,5)": 5,
    });
  });

  it("keeps an empty argument empty through IF, CHOOSE, LET and LAMBDA", () => {
    check({
      "IF(TRUE,,1)": 0,
      "IF(TRUE,,1)+1": 1,
      'IF(TRUE,,1)&"x"': "x",
      'IF(TRUE,,1)=""': true,
      "ISBLANK(IF(TRUE,,1))": true,
      "LET(a,IF(TRUE,,1),ISBLANK(a))": true,
      "ISOMITTED(IF(TRUE,,1))": true,
      "ISOMITTED(CHOOSE(1,,2))": true,
      "ISOMITTED(IFERROR(1/0,IF(TRUE,,1)))": true,
      "ISOMITTED(IFNA(,1))": true,
      "ISOMITTED(+IF(TRUE,,1))": true,
      "ISOMITTED(@IF(TRUE,,1))": true,
      "LET(a,,ISOMITTED(a))": true,
      "ISOMITTED(LAMBDA(a,a)(IF(TRUE,,1)))": true,
      "LAMBDA(a,ISOMITTED(a))(IF(TRUE,,1))": true,
      "ISOMITTED(IFS(TRUE,))": false,
      'IFS(FALSE,1,TRUE,LET(a,,a))&"x"': "0x",
      "INDEX(IF(TRUE,,1),1)": "#VALUE!",
      "LET(a,,ROW(a))": "#VALUE!",
      "LET(a,,COLUMN(a))": "#VALUE!",
    });
  });

  it("tells a blank cell from an empty argument", () => {
    const blankHost = new Parser();
    const seen = [];

    blankHost.setFunction("ARGS", (params) => seen.push(params));
    // No listener: every cell is `undefined`, as a host may answer.
    blankHost.parse("ARGS(A9,,IF(TRUE,A9),IF(TRUE,,1),LET(a,A9,a))");

    expect(seen).toEqual([[null, undefined, null, undefined, null]]);
  });

  it("supports optional LAMBDA parameters", () => {
    check({
      "LAMBDA([a],a)()": 0,
      "LAMBDA([a],ISBLANK(a))()": true,
      "LAMBDA(a,[b],ISOMITTED(b))(1)": true,
      "LAMBDA(a,[b],ISOMITTED(b))(1,)": true,
      "LAMBDA(a,[b],a+b)(1,2)": 3,
      "LAMBDA(a,[b],LAMBDA(c,ISOMITTED(c))(b))(1)": true,
      'LAMBDA(a,[b],[c],IF(ISOMITTED(b),"o","g")&IF(ISOMITTED(c),"o","g"))(1,,3)':
        "og",
      "LAMBDA(a,[1],a)(1)": "#VALUE!",
      "LAMBDA(a,[b,c],a)(1)": "#VALUE!",
      "_xlfn.LAMBDA(_xlpm.a,_xlop.b,_xlpm.a+_xlpm.b)(1,2)": 3,
      "BYROW({1,2;3,4},_xleta.SUM)": [[3], [7]],
    });
    expect(parser.getReferences("LAMBDA(a,[b1],b1+C1)")).toHaveLength(1);
  });

  it("passes references through LAMBDA", () => {
    check({
      "LAMBDA(r,ROW(r))(A5)": 5,
      "LAMBDA(r,ISREF(r))(A1)": true,
      "ROWS(LAMBDA(x,x)(A1:A3):A1)": 3,
      "SUM(LAMBDA(r,INDEX(r,2):A5)(A1:A3))": 14,
      "LET(f,LAMBDA(r,COLUMN(r)),f(C4))": 3,
      // Logicals in a cell are ignored, whatever the way to the cell.
      "SUM(C4)": 0,
      "LAMBDA(r,SUM(r))(C4)": 0,
      "LAMBDA(r,r+1)(C4)": 2,
      "LAMBDA(x,IFERROR(x,5))(C2)": 5,
    });
  });

  it("does not let a LET value hide the function of its name", () => {
    check({
      "LET(max,MAX(A1:A3),MAX(max,1))": 3,
      "LET(sum,5,SUM(sum,1)+sum)": 11,
      "LET(index,2,INDEX(A1:A5,index))": 2,
      "LET(f,5,f(1))": "#VALUE!",
      "LET(ABS,LAMBDA(x,x+1),ABS(-3))": -2,
    });
  });

  it("evaluates @ in both forms, keeping references", () => {
    const at = { row: 1, column: 7 };

    expect(value("_xlfn.SINGLE(A1:A3)", at)).toBe(2);
    expect(value("ISREF(@A1:A3)", at)).toBe(true);
    expect(value("ISREF(_xlfn.SINGLE(A1:A3))", at)).toBe(true);
    expect(value("ROW(@A1:A3)", at)).toBe(2);
    expect(value("@LAMBDA(x,x)(A2:A4)", { row: 0, column: 9 })).toBe("#VALUE!");
    check({
      "SINGLE({1,2})": 1,
      "SUM(_xlfn.SINGLE(_xlfn.SEQUENCE(3)))": 1,
      "@-{5,6}": -5,
      "ISREF(@SEQUENCE(2))": false,
      "_xlfn.SINGLE()": "#VALUE!",
    });
  });

  it("is FALSE for ISREF of anything but a reference", () => {
    check({
      "ISREF(5)": false,
      'ISREF("x")': false,
      "ISREF(#N/A)": false,
      "ISREF({1,2,3})": false,
      "ISREF(A1:B2)": true,
    });
  });

  it("is #REF! for one index into a range of rows and columns", () => {
    check({
      "INDEX(A1:B3,2)": "#REF!",
      "SUM(INDEX(A1:B3,2))": "#REF!",
      "INDEX(A1:B3,0)": "#REF!",
      "INDEX(A1:B3,2,0)": [[2, "y"]],
      "INDEX(A1:B3,2,)": [[2, "y"]],
      "INDEX(A1:A3,2)": 2,
      "INDEX(A1:B1,2)": "x",
      "SUM(INDEX({1,2;3,4},2))": 7,
    });
  });
});
