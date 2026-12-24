import { createWildcardMatcher } from "../../../src/helper/wildcard";
import Parser from "../../../src/parser";

describe("createWildcardMatcher", () => {
  const test = (pattern, text) => createWildcardMatcher(pattern).test(text);
  const search = (pattern, text, from) =>
    createWildcardMatcher(pattern).search(text, from);

  it("matches the whole text, ignoring case", () => {
    expect(test("a*c", "ABBC")).toBe(true);
    expect(test("a*c", "abcd")).toBe(false);
    expect(test("a?c", "abc")).toBe(true);
    expect(test("a?c", "ac")).toBe(false);
    expect(test("ab*ba", "aba")).toBe(false);
    expect(test("*", "")).toBe(true);
    expect(test("ÉTÉ*", "été 2020\n")).toBe(true);
  });

  it("takes escaped wildcards literally", () => {
    expect(test("~*~?~~", "*?~")).toBe(true);
    expect(test("~*", "a")).toBe(false);
    expect(test("a~b~", "ab~")).toBe(true);
  });

  it("finds the first match at or after an index", () => {
    expect(search("n*e", "The one")).toBe(5);
    expect(search("b", "abab", 2)).toBe(3);
    expect(search("", "abc", 3)).toBe(3);
    expect(search("a*z", "abc")).toBe(-1);
  });

  it("answers in linear time", () => {
    const parser = new Parser();
    const many = "*a".repeat(12);
    const start = performance.now();
    expect(parser.parse(`SEARCH("${many}b",REPT("a",30000))`).error).toBe(
      "#VALUE!"
    );
    parser.setVariable("cells", [["a".repeat(30000)]]);
    expect(parser.parse(`COUNTIF(cells,"${many}b")`).result).toBe(0);
    expect(performance.now() - start).toBeLessThan(5000);
  });

  it("does not start a SEARCH match before start_num", () => {
    const parser = new Parser();
    expect(parser.parse('SEARCH("?",UNICHAR(128512)&"a",2)').result).toBe(2);
  });
});
