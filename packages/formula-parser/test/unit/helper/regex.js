import { compilePattern } from "../../../src/helper/regex";
import Parser from "../../../src/parser";

const first = (pattern, text, ignoreCase = false) => {
  const match = compilePattern(pattern, ignoreCase).exec(text);
  return match && [match.index, ...match];
};
const evaluate = (formula) => {
  const { error, result } = new Parser().parse(formula);
  return error || result;
};

// Expected results computed with PCRE2 10.49, compiled as Excel does it:
// UTF, UCP, ALT_EXTENDED_CLASS and line ends of any of CR, LF and CR LF.
describe("compilePattern", () => {
  it.each([
    ["(a|ab)(c|bcd)(d*)", "abcd", [0, "abcd", "a", "bcd", ""]],
    ["(a*)*", "b", [0, "", ""]],
    ["(a|(b))+", "ba", [0, "ba", "a", "b"]],
    ["(?:(a)|b)*?c", "abc", [0, "abc", "a"]],
    ["(?<y>\\d{4})-(?P<m>\\d\\d)", "in 2024-05", [3, "2024-05", "2024", "05"]],
    ["(a)?b\\1", "b", null],
    ["(?i)ab(?-i)c", "ABC ABc", [4, "ABc"]],
    ["a(?i:b)c", "aBc", [0, "aBc"]],
    ["(?x) a b # c", "ab", [0, "ab"]],
    ["(?>a+)ab", "aaab", null],
    ["a++b", "aab", [0, "aab"]],
    ["(?<=(\\d)(\\d))x", "12x", [2, "x", "1", "2"]],
    ["foo\\Kbar", "foobar", [3, "bar"]],
    ["^[[:alpha:]][[:digit:]]$", "a5", [0, "a5"]],
    ["[]a-]+", "x]a-", [1, "]a-"]],
    ["\\Qa.b\\E", "axb a.b", [4, "a.b"]],
    ["a\\Rb", "a\r\nb", [0, "a\r\nb"]],
    ["a.b", "a\rb", null],
    ["a$", "a\r\n", [0, "a"]],
    ["(?<=\\v)\\v", "\r\n", null],
    ["\\d\\w", "٣é", [0, "٣é"]],
    ["[[:alpha:]]", "1é", [1, "é"]],
    ["(?i)[[:upper:]]", "a", null],
    ["[a-z&&[^aeiou]]+", "aeb", [2, "b"]],
    ["[\\w--\\d]+", "12ab", [2, "ab"]],
    ["[ab~~bc]+", "bca", [1, "ca"]],
    ["^a{,3}$", "aa", [0, "aa"]],
    ["\\N{U+41}\\012", "A\n", [0, "A\n"]],
    ["\\p{xwd}\\p{Greek}", "_α", [0, "_α"]],
    ["c$", "abc\n", [2, "c"]],
    ["\\p{Lu}\\P{L}", "aÉ1", [1, "É1"]],
    ["^.$", "😀", [0, "😀"]],
  ])("%s on %j", (pattern, text, expected) => {
    const actual = first(pattern, text);
    expect(actual && actual.map((v) => v ?? null)).toEqual(expected);
  });

  it.each([
    "a**",
    "(",
    ")",
    "[b-a]",
    "[[:foo:]]",
    "\\y",
    "\\2(a)",
    "a{3,2}",
    "[:digit:]",
    "[--a]",
    "\\u0041",
    "(?=a\\K)",
  ])("rejects %s", (pattern) => {
    expect(() => compilePattern(pattern, false)).toThrow();
  });
});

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
