import { clearMeasureTextCache, getCellTextInfo } from "../../src/modules/text";

/** A canvas on which every character is 10 wide and 10 high. */
const canvas = () => ({
  font: "",
  textAlign: "",
  textBaseline: "",
  measureText: (text) => ({
    width: Array.from(text).length * 10,
    actualBoundingBoxAscent: 8,
    actualBoundingBoxDescent: 2,
  }),
});
const sheet = { zoomRatio: 1, defaultFontSize: 10, lang: "en" };

const layout = (cell, characters, height = 1000) =>
  getCellTextInfo(cell, canvas(), sheet, {
    cellWidth: characters * 10 + 2,
    cellHeight: height,
  });
/** The lines, with | between the formats. */
const lines = (cell, characters, height) => {
  const out = {};
  layout(cell, characters, height).values.forEach(({ top, content }) => {
    (out[top] ??= []).push(content);
  });
  return Object.values(out).map((parts) => parts.join("|"));
};
const wrapped = (text) => ({ v: text, m: text, tb: "2" });
const rich = (...parts) => ({
  tb: "2",
  ct: { t: "inlineStr", fa: "General", s: parts.map((v) => ({ v, fs: 10 })) },
});

beforeEach(clearMeasureTextCache);

test.each([
  // letters outside Latin-1 do not end a line
  ["kočka řeže", 5, ["kočka", "řeže"]],
  ["Příliš žluťoučký kůň", 11, ["Příliš ", "žluťoučký ", "kůň"]],
  ["well-known fact", 8, ["well-", "known ", "fact"]],
  ["from -5 to", 6, ["from ", "-5 to"]],
  // a longer word is split, joined characters are not
  ["a rozpočtový", 5, ["a ", "rozpo", "čtový"]],
  ["😀😀😀", 2, ["😀😀", "😀"]],
  // no line starts with a full stop
  ["日本語。日本", 3, ["日本", "語。日", "本"]],
  ["one\ntwo\r\n\nthree", 20, ["one", "two", "", "three"]],
  ["end\n", 20, ["end", ""]],
])("the lines of %j", (text, characters, expected) => {
  expect(lines(wrapped(text), characters)).toEqual(expected);
  // text with formats is laid out the same way
  expect(lines(rich(text), characters)).toEqual(expected);
});

test("a word of several formats stays together", () => {
  expect(lines(rich("one tw", "o three", " four"), 8)).toEqual([
    "one tw|o ",
    "three| ",
    "four",
  ]);
});

test("without wrapping only line feeds end a line of rich text", () => {
  const cell = { ...rich("one two three\nfour"), tb: "1" };
  expect(lines(cell, 5)).toEqual(["one two three", "four"]);
});

test("a number without a text of its own is shown", () => {
  expect(lines({ v: 5 }, 5)).toEqual(["5"]);
  expect(lines({ v: true, tb: "2" }, 5)).toEqual(["TRUE"]);
});

test("stacked text has a character of rich text on each line", () => {
  const stacked = (cell) =>
    layout({ ...cell, tr: "3" }, 20).values.map((x) => x.content);
  expect(stacked(rich("ab", "c"))).toEqual(["a", "b", "c"]);
  expect(stacked({ v: "a😀", m: "a😀" })).toEqual(["a", "😀"]);
});

test("half sizes of fonts are kept", () => {
  expect(layout({ v: "a", m: "a", fs: 10.5 }, 5).values[0].style).toMatch(
    /10\.5pt/
  );
});

test("a long word is split in linear time", () => {
  const started = performance.now();
  expect(lines(wrapped("x".repeat(32767)), 10, null)).toHaveLength(3277);
  expect(lines(rich("ab ".repeat(10922)), 10)).toHaveLength(3641);
  expect(performance.now() - started).toBeLessThan(5000);
});
