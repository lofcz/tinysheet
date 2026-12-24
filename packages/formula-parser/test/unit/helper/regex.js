import Parser from "../../../src/parser";

const evaluate = (formula) => {
  const { error, result } = new Parser().parse(formula);
  return error || result;
};

describe("REGEX functions", () => {
  it("answer on patterns that would backtrack without end", () => {
    const start = performance.now();
    expect(evaluate('REGEXTEST(REPT("a",32000)&"b","^(a+)+$")')).toBe(false);
    expect(evaluate('REGEXTEST(REPT("a",32000),"(.*)*x")')).toBe(false);
    expect(evaluate('REGEXREPLACE(REPT("a",32000),"(a|a)*b","")')).toBe(
      "a".repeat(32000)
    );
    // Only back-references can exceed the match limit on a text this short.
    expect(evaluate('REGEXTEST(REPT("a",60),"^((a+)+)\\1\\1b")')).toBe(
      "#VALUE!"
    );
    expect(performance.now() - start).toBeLessThan(5000);
  });

  it("step over characters outside the basic plane", () => {
    expect(evaluate('REGEXREPLACE(UNICHAR(128512)&"a","x*","-")')).toBe(
      "-😀-a-"
    );
  });

  it("stop when the result exceeds the cell limit", () => {
    const start = performance.now();
    expect(evaluate('REGEXREPLACE(REPT("a",32000),"a",REPT("b",16000))')).toBe(
      "#VALUE!"
    );
    expect(performance.now() - start).toBeLessThan(5000);
  });

  it("follow PCRE2 where JavaScript differs", () => {
    expect(evaluate('REGEXTEST("5","[[:digit:]]")')).toBe(true);
    expect(evaluate('REGEXTEST("a"&CHAR(10),"a$")')).toBe(true);
    expect(evaluate('REGEXREPLACE("x1","(?<n>\\d)","[${n}]")')).toBe("x[1]");
  });
});
