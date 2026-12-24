import { makeContext } from "../formula/helpers";
import { Canvas } from "../../src/canvas";
import { registerCellDecorator } from "../../src/modules/extensions";
import { cellWithoutFormats } from "../../src/modules/clearFormat";
import { handleTextSize } from "../../src/modules/toolbar";
import { select } from "../clipboard/helpers";

const LONG = "a very long text";

/** A 2D context with characters 10px wide that records drawn texts. */
function recorder() {
  const texts = [];
  const target = {
    texts,
    font: "",
    fillText: (text) => texts.push(text),
    measureText: (text) => ({
      width: `${text}`.length * 10,
      actualBoundingBoxAscent: 8,
      actualBoundingBoxDescent: 2,
    }),
  };
  return new Proxy(target, {
    get: (t, key) => (key in t ? t[key] : () => {}),
  });
}

function draw(cells, config = {}) {
  const ctx = makeContext({ rows: 2, cols: 8 });
  const widths = Array.from({ length: 8 }, (_, c) =>
    config.colhidden?.[c] == null ? 50 : 0
  );
  let x = 0;
  Object.assign(ctx, {
    config,
    visibledatarow: [20, 40],
    visibledatacolumn: widths.map((w) => (x += w)),
    rowHeaderWidth: 0,
    columnHeaderHeight: 0,
    devicePixelRatio: 1,
    luckysheetTableContentHW: [400, 40],
    showGridLines: true,
    defaultcollen: 50,
    ch_width: 400,
  });
  Object.assign(ctx.luckysheetfile[0].data[0], cells);
  const c2d = recorder();
  const canvas = new Canvas({ getContext: () => c2d }, ctx);
  canvas.drawMain({ scrollWidth: 0, scrollHeight: 0 });
  return { ctx, canvas, texts: c2d.texts, c2d };
}

const span = ({ canvas, c2d }) => {
  const item = canvas.getCellOverflowMap(c2d, 0, 7, 0, 0)[0]?.[0];
  return item ? [item.stc, item.edc] : null;
};

describe("a text longer than its column", () => {
  test("runs over blank cells, also with no wrapping of its own", () => {
    const text = { v: LONG, m: LONG };
    expect(span(draw([text]))).toEqual([0, 3]);
    expect(span(draw([{ ...text, tb: "1" }]))).toEqual([0, 3]);
    const cleared = cellWithoutFormats({ ...text, tb: "1", bl: 1 });
    expect(span(draw([cleared]))).toEqual([0, 3]);
  });

  test.each([
    ["clipped text", { tb: "0" }],
    ["wrapped text", { tb: "2" }],
    ["shrunk text", { sk: 1 }],
    ["an error", { ct: { fa: "General", t: "e" } }],
  ])("%s stays in its cell", (_, format) => {
    expect(span(draw([{ v: LONG, m: LONG, ...format }]))).toBeNull();
  });

  test("is drawn when the last column it runs over is hidden", () => {
    const next = { v: "x", m: "x" };
    const text = { v: LONG, m: LONG };
    expect(draw([text, null, next], { colhidden: { 1: 0 } }).texts).toContain(
      LONG
    );
    expect(
      draw([text, null, null, next], { colhidden: { 2: 0 } }).texts
    ).toContain(LONG);
  });

  test("keeps the marks of its cell", () => {
    const marked = [];
    const off = registerCellDecorator("test", {
      drawForeground: ({ c, cell }) => cell && marked.push(c),
    });
    try {
      draw([{ v: LONG, m: LONG }]);
    } finally {
      off();
    }
    expect(marked).toEqual([0]);
  });
});

describe("font size and row height", () => {
  const heights = (zoomRatio, cells, config = {}) => {
    const { ctx } = draw(cells, config);
    ctx.zoomRatio = zoomRatio;
    ctx.luckysheetCellUpdate = [];
    ctx.luckysheetfile[0].config = config;
    const c2d = recorder();
    c2d.measureText = () => {
      const px = Number(/([\d.]+)p[tx]/.exec(c2d.font)?.[1] ?? 10);
      return {
        width: px,
        actualBoundingBoxAscent: px,
        actualBoundingBoxDescent: 0,
      };
    };
    select(ctx, "A1");
    handleTextSize(ctx, document.createElement("div"), 36, c2d);
    return ctx.config.rowlen?.[0];
  };
  const text = { v: "a", m: "a" };

  test("do not depend on the zoom", () => {
    const height = heights(1, [{ ...text }]);
    expect(height).toBeGreaterThan(30);
    expect(Math.abs(heights(2, [{ ...text }]) - height)).toBeLessThanOrEqual(2);
  });

  test("leave merged cells and heights set by hand alone", () => {
    const mc = { r: 0, c: 0, rs: 2, cs: 1 };
    expect(heights(1, [{ ...text, mc }])).toBeUndefined();
    expect(
      heights(1, [{ ...text }], { rowlen: { 0: 25 }, customHeight: { 0: 1 } })
    ).toBe(25);
  });
});
