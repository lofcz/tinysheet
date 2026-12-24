import Parser from "../../../src/parser";

const evaluate = (formula, cells = {}) => {
  const parser = new Parser();
  Object.keys(cells).forEach((name) => parser.setVariable(name, cells[name]));
  const { error, result } = parser.parse(formula);
  return error || result;
};

describe("functions given oversized input", () => {
  let start;

  beforeEach(() => {
    start = performance.now();
  });
  afterEach(() => {
    expect(performance.now() - start).toBeLessThan(5000);
  });

  it("refuse arrays too large to build", () => {
    expect(evaluate("MUNIT(100000)")).toBe("#NUM!");
    expect(evaluate('TEXTSPLIT(REPT(",",16000)&REPT(";",16000),",",";")')).toBe(
      "#NUM!"
    );
    expect(evaluate("LEFT(SEQUENCE(100000),SEQUENCE(1,1000))")).toBe("#NUM!");
    expect(evaluate("MMULT(SEQUENCE(20000),SEQUENCE(1,16000))")).toBe("#NUM!");
  });

  it("does not build an array for every element of a lifted size", () => {
    expect(evaluate("SUM(SEQUENCE(SEQUENCE(20000)))")).toBe(20000);
    expect(evaluate("SUM(EXPAND(1,SEQUENCE(20000)))")).toBe(20000);
    expect(evaluate("SUM(MUNIT(SEQUENCE(16000)))")).toBe(16000);
  });

  it("SUBSTITUTE refuses a result over the cell limit before building it", () => {
    expect(evaluate('SUBSTITUTE(REPT("a",32000),"a",REPT("b",16000))')).toBe(
      "#VALUE!"
    );
    expect(evaluate('LEN(SUBSTITUTE(REPT("a",32767),"a","b"))')).toBe(32767);
  });

  it("TEXTSPLIT looks for many delimiters in one pass", () => {
    const text = "a".repeat(200000);
    const delimiters = [
      ["a", ...Array.from({ length: 2000 }, (_, i) => `-${i}`)],
    ];
    expect(
      evaluate("COLUMNS(TEXTSPLIT(text,delimiters))", { text, delimiters })
    ).toBe(200001);
  });

  it("TRIM and number parsing do not rescan long runs", () => {
    const cells = {
      blanks: `a${" ".repeat(400000)}b`,
      digits: [[`${"1".repeat(400000)}x`]],
    };
    expect(evaluate("TRIM(blanks)", cells)).toBe("a b");
    expect(evaluate("COUNTIF(digits,1)", cells)).toBe(0);
  });
});
