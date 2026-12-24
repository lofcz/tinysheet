import Parser from "../../../src/parser";

const evaluate = (formula) => {
  const { error, result } = new Parser().parse(formula);
  return error || result;
};

describe("text functions", () => {
  // Recorded from Excel 16.
  it.each([
    ['LEN("😀")', 1],
    ['LEFT("😀a",1)', "😀"],
    ['RIGHT("😀")', "😀"],
    ['MID("😀ab",2,1)', "a"],
    ['MID("hello",1E10,1)', "#VALUE!"],
    ["LEN(123456789012345678)", 18],
    ['TEXTJOIN(",",,{"a","","b"})', "a,b"],
    ['TEXTSPLIT("a,b",",","")', "#VALUE!"],
    ['TEXTSPLIT("1,2",",",,,,{"p"})', "#VALUE!"],
  ])("%s", (formula, expected) => {
    expect(evaluate(formula)).toBe(expected);
  });

  it("FIND and SEARCH count characters as LEN does", () => {
    expect(evaluate('FIND("b","😀ab")')).toBe(3);
    expect(evaluate('SEARCH("B","😀bb",3)')).toBe(3);
    expect(evaluate('RIGHT("a😀b",2)')).toBe("😀b");
  });

  it("VALUE reads hours up to 9999", () => {
    expect(evaluate('VALUE("100:00")')).toBeCloseTo(100 / 24, 12);
    expect(evaluate('VALUE("13:00 PM")')).toBe("#VALUE!");
  });

  it("times need a space before AM and PM", () => {
    expect(evaluate('VALUE("10:30 am")')).toBe(0.4375);
    expect(evaluate('VALUE("10:30am")')).toBe("#VALUE!");
    expect(evaluate('TIMEVALUE("10:30pm")')).toBe("#VALUE!");
  });
});

describe("numbers beyond the range of a cent", () => {
  it("BAHTTEXT ends for every number", () => {
    const start = performance.now();
    expect(evaluate("BAHTTEXT(1E307)")).toMatch(/^สิบล้าน.*บาทถ้วน$/);
    expect(performance.now() - start).toBeLessThan(5000);
    expect(evaluate("BAHTTEXT(1E22)")).toBe("หนึ่งหมื่นล้านล้านล้านบาทถ้วน");
    expect(evaluate("BAHTTEXT(77.225)")).toBe("เจ็ดสิบเจ็ดบาทยี่สิบสามสตางค์");
  });

  it("DOLLAR writes all digits and up to 127 decimals", () => {
    expect(evaluate("DOLLAR(1E22)")).toBe("$10,000,000,000,000,000,000,000.00");
    expect(evaluate("DOLLAR(1.5,120)")).toBe(`$1.5${"0".repeat(119)}`);
    expect(evaluate("DOLLAR(5,-400)")).toBe("$0");
    expect(evaluate("DOLLAR(-1234.567,-2)")).toBe("($1,200)");
    expect(evaluate("DOLLAR(-0.001)")).toBe("$0.00");
  });
});

describe("invalid arguments", () => {
  it.each([
    ['INFO("constructor")', "#VALUE!"],
    ["FACT(-0.5)", "#NUM!"],
    ["FACT(0.5)", 1],
    // Recorded from Excel 16.
    ["SERIESSUM(,1,1,1)", "#N/A"],
    ["SERIESSUM(1,1,1,)", "#N/A"],
    ["SERIESSUM(TRUE,1,1,1)", "#VALUE!"],
  ])("%s", (formula, expected) => {
    expect(evaluate(formula)).toBe(expected);
  });

  it("ENCODEURL refuses half a surrogate pair", () => {
    const parser = new Parser();
    parser.setVariable("half", "a\ud83d");
    expect(parser.parse("ENCODEURL(half)").error).toBe("#VALUE!");
    parser.setVariable("whole", "😀");
    expect(parser.parse("ENCODEURL(whole)").result).toBe("%F0%9F%98%80");
  });
});
