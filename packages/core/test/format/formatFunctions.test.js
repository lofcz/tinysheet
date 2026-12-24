import { input, makeContext, value } from "../formula/helpers";
import { Parser } from "@lofcz/tinysheet-formula-parser";
import { setFormatLocale, setNumberSeparators } from "../../src/modules/format";

/** A function called in a formula: its result, or the error as "#VALUE!". */
const call =
  (name) =>
  (...args) => {
    const parser = new Parser();
    args.forEach((arg, i) => parser.setVariable(`arg_${i}`, arg));
    const list = args.map((_, i) => `arg_${i}`).join(",");
    const { result, error } = parser.parse(`${name}(${list})`);
    return error ?? result;
  };
const TEXT = call("TEXT");
const DOLLAR = call("DOLLAR");
const FIXED = call("FIXED");

// Expected values are Excel's documented / observed results.
describe("TEXT", () => {
  test.each([
    [1234.567, "$#,##0.00", "$1,234.57"],
    [0.285, "0.0%", "28.5%"],
    [45366, "dddd, mmmm d, yyyy", "Friday, March 15, 2024"],
    [45366, "mm/dd/yy", "03/15/24"],
    [45366, "yyyy-mm-dd", "2024-03-15"],
    [0.75, "h:mm AM/PM", "6:00 PM"],
    [1.5, "[h]:mm", "36:00"],
    [4.34, "# ?/?", "4 1/3"],
    [1234, "0000000", "0001234"],
    [12200000, "0.00E+00", "1.22E+07"],
    [123456789, "000-00-0000", "123-45-6789"],
    [1234.5678, "0.00", "1234.57"],
    [1234.5678, "#,##0", "1,235"],
    [-5, "0;(0)", "(5)"],
    [0, '0;-0;"zero"', "zero"],
    [5, '0" items"', "5 items"],
    [1234.5678, "General", "1234.5678"],
    [1, "[Red]0.00", "1.00"],
    [12345678, '0.0,,"M"', "12.3M"],
  ])("TEXT(%p, %p) = %p", (v, fmt, expected) => {
    expect(TEXT(v, fmt)).toBe(expected);
  });

  test("numeric text is converted before formatting", () => {
    expect(TEXT("1234.5", "#,##0")).toBe("1,235");
    expect(TEXT("12%", "0.0")).toBe("0.1");
    expect(TEXT("3/15/2024", "yyyy-mm-dd")).toBe("2024-03-15");
    expect(TEXT("12:30", "h:mm AM/PM")).toBe("12:30 PM");
  });

  test("other text goes through the text section", () => {
    expect(TEXT("abc", "0.00")).toBe("abc");
    expect(TEXT("abc", '0;-0;0;"<"@">"')).toBe("<abc>");
  });

  test("booleans, blanks and numeric format arguments", () => {
    expect(TEXT(true, "0")).toBe("TRUE");
    expect(TEXT(null, "0.00")).toBe("0.00");
    expect(TEXT(5, "")).toBe("");
    expect(TEXT(1234.5, 0)).toBe("1235");
  });

  test("a range gives a text per value", () => {
    expect(TEXT([[0.5, 2]], "0%")).toEqual([["50%", "200%"]]);
  });

  test("errors", () => {
    expect(TEXT(new Error("DIV/0"), "0")).toBe("#DIV/0!");
    expect(TEXT("#N/A", "0")).toBe("#N/A");
    expect(TEXT(5, "0.0.0.0;;;;;")).toBe("#VALUE!");
    expect(TEXT(-1, "yyyy")).toBe("#VALUE!");
    expect(TEXT(5)).toBe("#N/A");
  });
});

describe("DOLLAR", () => {
  test.each([
    [[1234.567, 2], "$1,234.57"],
    [[1234.567, -2], "$1,200"],
    [[-1234.567, -2], "($1,200)"],
    [[-0.123, 4], "($0.1230)"],
    [[99.888], "$99.89"],
    [[1.005, 2], "$1.01"],
    [[1234.5, 0], "$1,235"],
    [["1,234.5"], "$1,234.50"],
    [[true], "$1.00"],
  ])("DOLLAR(%p) = %p", (args, expected) => {
    expect(DOLLAR(...args)).toBe(expected);
  });

  test("errors", () => {
    expect(DOLLAR("abc")).toBe("#VALUE!");
    expect(DOLLAR(1, 128)).toBe("#VALUE!");
  });
});

describe("FIXED", () => {
  test.each([
    [[1234.567, 1], "1,234.6"],
    [[1234.567, -1], "1,230"],
    [[-1234.567, -1, true], "-1230"],
    [[44.332], "44.33"],
    [[1.005, 2], "1.01"],
    [[-2.5, 0], "-3"],
    [[1234567.891, 2, false], "1,234,567.89"],
    [[1234567.891, 2, true], "1234567.89"],
    [[0.5, 0], "1"],
  ])("FIXED(%p) = %p", (args, expected) => {
    expect(FIXED(...args)).toBe(expected);
  });

  test("errors", () => {
    expect(FIXED("abc")).toBe("#VALUE!");
  });
});

describe("in formulas", () => {
  const parser = new Parser();

  test.each([
    ['TEXT(1234.567, "$#,##0.00")', "$1,234.57"],
    ['text(0.5, "0%")', "50%"],
    ['Text(45366, "d-mmm-yy")', "15-Mar-24"],
    ['TEXT(1/3, "# ?/?")', " 1/3"],
    ['"Total: "&TEXT(1234.5, "#,##0.00")', "Total: 1,234.50"],
    ["DOLLAR(-1234.567, -2)", "($1,200)"],
    ["FIXED(1234.567, 1)", "1,234.6"],
  ])("=%s", (formula, expected) => {
    expect(parser.parse(formula)).toEqual({ error: null, result: expected });
  });

  test("errors surface as Excel error values", () => {
    expect(parser.parse('TEXT(1, "0.0.0.0;;;;;")').error).toBe("#VALUE!");
    expect(parser.parse('TEXT(1/0, "0")').error).toBe("#DIV/0!");
  });
});

describe("with the regional settings of the workbook", () => {
  const formulas = (entries) => {
    const ctx = makeContext();
    return Object.fromEntries(
      Object.entries(entries).map(([a1, formula]) => {
        input(ctx, a1, formula);
        return [a1, value(ctx, a1)];
      })
    );
  };
  afterEach(() => {
    setNumberSeparators();
    setFormatLocale({ locale: "" });
  });

  test("texts are written and read as in cells", () => {
    setNumberSeparators({ decimal: ",", group: "\u00a0" });
    setFormatLocale({ locale: "cs-CZ" });
    expect(
      formulas({
        A1: '=TEXT(1234.5,"#,##0.00")',
        A2: "=FIXED(1234.5,1)",
        A3: '=1.5&" m"',
        A4: '=VALUE("1 234,5")',
        A5: '="1,5"*2',
        A6: '=DATEVALUE("24.12.2026")',
        A7: '=TEXT(DATE(2026,12,24),"mmmm")',
        A8: "=SUM(1.5,2)",
      })
    ).toEqual({
      A1: "1\u00a0234,50",
      A2: "1\u00a0234,5",
      A3: "1,5 m",
      A4: 1234.5,
      A5: 3,
      A6: 46380,
      A7: "prosinec",
      A8: 3.5,
    });
  });

  test("without any they are American", () => {
    expect(
      formulas({
        A1: '=TEXT(1234.5,"#,##0.00")',
        A2: '=VALUE("1,234.5")',
        A3: '=DATEVALUE("12/24/2026")',
      })
    ).toEqual({ A1: "1,234.50", A2: 1234.5, A3: 46380 });
  });
});
