// Arithmetic, comparison and text conversion as recorded in Excel 16:
// - OPERATOR, COERCION, LEN and VALUE rows of the formula conformance corpus
//   of XLibur (github.com/XLibur/XLibur, FormulaConformance/*.tsv);
// - the comparison table of Apache POI's NumberToTextConverter.
import Parser from "../../../../src/parser";
import errorId from "../../../../src/error";
import { formatGeneral, parseNumericText } from "../../../../src/helper/value";
import { attachSheet, plain } from "./sheet-fixture.mjs";

describe(".parse() numbers and text", () => {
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

  it("cuts a written number after 15 digits", () => {
    // TBILLPRICE with 5.806451612903227 in XLibur's record, and
    // Microsoft's "Excel specifications and limits": number precision
    check({
      "5.806451612903227=5.80645161290322": true,
      "5.806451612903227=5.80645161290323": false,
      "1-1.0000000000000018": 0,
      "1234567890123456780": 1234567890123450000,
      "123456789012345678.5": 123456789012345000,
      "0.000012345678901234567E5": 1.23456789012345,
      "{0.1234567890123456}": [[0.123456789012345]],
      123456789012345: 123456789012345,
    });
  });

  it("cancels only the sum that ends the formula", () => {
    Object.entries({
      near2: 1.0000000000000002,
      near16: 1.0000000000000016,
      near18: 1.0000000000000018,
      nine: 9.500000000000014,
      whole: 2 ** 52,
      two: 1.9999999999999982,
    }).forEach(([name, number]) => parser.setVariable(name, number));
    check({
      "1-near16": 0,
      "1-near18": -1.7763568394002505e-15,
      "9.5-nine": -1.4210854715202004e-14,
      "whole-(whole+7)": 0,
      "whole-(whole+8)": -8,
      "2-two": 0,
      "two-2": -1.7763568394002505e-15,
      "1+-near16": 0,
      "(1)-(near2)": 0,
      "(1-near2)": -2.220446049250313e-16,
      "IF(TRUE,1-near2)": -2.220446049250313e-16,
      "1*(0.5-0.4-0.1)": -2.7755575615628914e-17,
      "{1,2}-IF({1,0},near2,1)": [[0, 1]],
    });
  });

  it("takes odd roots of negative numbers and refuses 1/0 in x^-n", () => {
    check({
      "(-8)^(1/3)": -2,
      "(-32)^0.2": -2,
      "(-1)^0.5": "#NUM!",
      "(-8)^(2/3)": "#NUM!",
      "(-2)^-1": -0.5,
      "1E-200^-2": "#DIV/0!",
      "1E-250^-1.5": "#DIV/0!",
      "2.2323972485981933E-103^-3": "#DIV/0!",
      "0^-0.5": "#DIV/0!",
      "0^0": "#NUM!",
      "2^1024": "#NUM!",
      "1E200^-2": 0,
    });
  });

  it("reads a typed subnormal number as 0 and keeps a computed one", () => {
    const tiny = "(2.9E-308-3E-308)";

    check({
      "1/1E-310": "#DIV/0!",
      "1E-310=0": true,
      "1E-300=0": false,
      [`1/${tiny}`]: "#DIV/0!",
      [`${tiny}=0`]: false,
    });
  });

  it("writes a number as text in up to 20 characters", () => {
    const cases = [
      [1.2345678901234568e-5, "1.23456789012346E-05"],
      [1.23456789e-5, "0.0000123456789"],
      [5.6789012345e-8, "0.000000056789012345"],
      [5.67890123456e-8, "5.67890123456E-08"],
      [9.999999999999123e-98, "9.99999999999912E-98"],
      [1.0000000000001235e-99, "1.0000000000001E-99"],
      [1.2345678901234578e-307, "1.2345678901235E-307"],
      [1.2345678901234568e13, "12345678901234.6"],
      [1.2345678901234568e15, "1234567890123460"],
      [-1.2345678901234567e19, "-12345678901234600000"],
      [-1.2345678901234568e20, "-1.23456789012346E+20"],
      [1.2345678901234577e99, "1.2345678901235E+99"],
      [2e50, "2E+50"],
      [2.2250738585072014e-308, "2.2250738585072E-308"],
      [2.225073858507201e-308, "0"],
      [123499.9999999999, "123500"],
      [9.999999999999999e-19, "0.000000000000000001"],
      [9.999999999999999e-20, "1E-19"],
      [9.999999999999999e20, "1E+21"],
    ];

    cases.forEach(([number, text]) => {
      expect([number, formatGeneral(number)]).toEqual([number, text]);
    });
    check({
      '1E-10&""': "0.0000000001",
      '1E+15&""': "1000000000000000",
      '1/30000&""': "3.33333333333333E-05",
    });
  });

  it("reads dates and times as Excel does", () => {
    const cases = {
      "1/1/1900": 1,
      "2/28/1900": 59,
      "3/1/1900": 61,
      "2020-01-15 06:00": 43845.25,
      "15-Jan-2020": 43845,
      "Jan-1904": 1462,
      "24:00": 1,
      "100:30": 100.5 / 24,
      "1/1/1899": null,
      "0050-01-01": null,
      "10:30am": null,
      "5a": null,
    };

    Object.keys(cases).forEach((text) => {
      expect([text, parseNumericText(text)]).toEqual([text, cases[text]]);
    });
    check({ '"15-Jan-2020"+1': 43846, '--"6:00 PM"': 0.75 });
  });

  it("reads numbers in text exactly", () => {
    expect(parseNumericText("1.1e23")).toBe(1.1e23);
    expect(parseNumericText("0.001e310")).toBe(1e307);
    expect(parseNumericText("1E400")).toBe(null);
    expect(parseNumericText("5 %")).toBe(0.05);
    expect(parseNumericText("$-5")).toBe(-5);
    expect(parseNumericText("-$-5")).toBe(null);
    expect(parseNumericText("--5")).toBe(null);
  });

  it("reads names in any case", () => {
    parser.setVariable("Rate", 3).setVariable("rate", 4);
    parser.setVariable("Total", 10);

    check({
      true: true,
      "IF(False,1,2)": 2,
      "SUM(true,true)": 2,
      "TOTAL+total": 20,
      Rate: 3,
      rate: 4,
      RATE: 4,
    });
  });
});

describe("error()", () => {
  it("knows no errors named like the properties of an object", () => {
    ["constructor", "toString", "__proto__", "hasOwnProperty"].forEach((name) =>
      expect(errorId(name)).toBe(null)
    );

    const parser = new Parser();

    parser.setFunction("BROKEN", () => {
      throw Error("constructor");
    });
    expect(parser.parse("BROKEN()")).toEqual({
      error: "#ERROR!",
      result: null,
    });
  });
});
