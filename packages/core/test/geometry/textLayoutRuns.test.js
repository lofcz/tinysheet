import { clearMeasureTextCache, getCellTextInfo } from "../../src/modules/text";

function canvas() {
  return {
    font: "",
    textAlign: "",
    textBaseline: "",
    measured: 0,
    measureText(s) {
      this.measured += s.length;
      return {
        width: s.length * 6,
        actualBoundingBoxAscent: 8,
        actualBoundingBoxDescent: 2,
      };
    },
  };
}
const sheet = { zoomRatio: 1, defaultFontSize: 10, lang: "en" };

beforeEach(clearMeasureTextCache);

test("a cell of many formatted runs is laid out in linear time", () => {
  const s = Array.from({ length: 30000 }, (_, i) => ({
    v: i % 10 === 9 ? " " : "a",
    fs: 10,
  }));
  const cell = { ct: { t: "inlineStr", s }, tb: "1" };
  const started = performance.now();
  const plain = getCellTextInfo(cell, canvas(), sheet, {
    cellWidth: 500,
    cellHeight: 20,
  });
  expect(plain.values).toHaveLength(30000);
  expect(plain.textWidthAll).toBe(180000);
  const wrapped = getCellTextInfo({ ...cell, tb: "2" }, canvas(), sheet, {
    cellWidth: 128,
    cellHeight: 20,
  });
  expect(wrapped.values).toHaveLength(30000);
  expect(wrapped.textWidthAll).toBe(120);
  expect(performance.now() - started).toBeLessThan(5000);
});

test("the width of a wrapped text is measured once", () => {
  const text = "x".repeat(32767);
  const c = canvas();
  const info = getCellTextInfo({ v: text, m: text, tb: "2" }, c, sheet, {});
  expect(info.textWidthAll).toBe(32767 * 6);
  expect(c.measured).toBeLessThan(2 * text.length);
});
