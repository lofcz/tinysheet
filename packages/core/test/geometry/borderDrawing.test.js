import { makeContext } from "../formula/helpers";
import { Canvas } from "../../src/canvas";
import { getBorderInfoComputeRange } from "../../src/modules/border";
import { stripBorders } from "../../src/modules/moveCells";

const border = (borderType, row, column, style = "1") => ({
  rangeType: "range",
  borderType: `border-${borderType}`,
  color: "#f00",
  style,
  range: [{ row, column }],
});

function sheet(config, { rows = 40, cols = 10 } = {}) {
  const ctx = makeContext({ rows, cols });
  ctx.config = config;
  ctx.luckysheetfile[0].config = config;
  ctx.visibledatarow = Array.from({ length: rows }, (_, i) => (i + 1) * 20);
  ctx.visibledatacolumn = Array.from({ length: cols }, (_, i) => (i + 1) * 70);
  ctx.luckysheetTableContentHW = [cols * 70 + 50, 200];
  ctx.rowHeaderWidth = 46;
  ctx.columnHeaderHeight = 20;
  ctx.showGridLines = false;
  return ctx;
}

/** The drawn sides, such as "2_1:lt". */
const sides = (ctx, r1, r2, c1, c2) =>
  Object.entries(getBorderInfoComputeRange(ctx, r1, r2, c1, c2))
    .map(
      ([key, b]) =>
        `${key}:${["l", "r", "t", "b"].filter((s) => b[s]).join("")}`
    )
    .filter((text) => !text.endsWith(":"))
    .sort();

describe("borders of a range that is partly scrolled out", () => {
  test.each([
    ["top", []],
    ["left", []],
    ["bottom", ["12_3:b", "12_4:b"]],
    ["right", ["10_4:r", "11_4:r", "12_4:r"]],
    ["outside", ["10_4:r", "11_4:r", "12_3:b", "12_4:rb"]],
  ])("%s", (type, expected) => {
    const ctx = sheet({ borderInfo: [border(type, [2, 12], [1, 4])] });
    expect(sides(ctx, 10, 30, 3, 9)).toEqual(expected);
  });

  test("a range out of view draws nothing", () => {
    ["top", "bottom", "left", "right", "all", "inside"].forEach((type) => {
      const ctx = sheet({ borderInfo: [border(type, [0, 5], [0, 2])] });
      expect(sides(ctx, 10, 30, 0, 9)).toEqual([]);
      expect(sides(ctx, 0, 9, 5, 9)).toEqual([]);
    });
  });
});

test("a merged area marked in its first cell only has no lines inside", () => {
  const merge = { "1_1": { r: 1, c: 1, rs: 2, cs: 2 } };
  const ctx = sheet({ merge, borderInfo: [border("all", [1, 2], [1, 2])] });
  ctx.luckysheetfile[0].data[1][1] = { v: 1, mc: merge["1_1"] };
  expect(sides(ctx, 0, 5, 0, 5)).toEqual([
    "1_1:lt",
    "1_2:rt",
    "2_1:lb",
    "2_2:rb",
  ]);
});

test("borders of a sheet with many merged areas are computed in linear time", () => {
  const merge = {};
  for (let r = 0; r < 20000; r += 1) {
    merge[`${r}_0`] = { r, c: 0, rs: 1, cs: 2 };
  }
  const ctx = sheet({
    merge,
    borderInfo: [border("left", [0, 19999], [5, 5])],
  });
  ctx.luckysheetfile[0].data = Array.from({ length: 20000 }, () => []);
  const start = Date.now();
  getBorderInfoComputeRange(ctx, 0, 19999, 0, 9);
  expect(Date.now() - start).toBeLessThan(5000);
});

describe("borders around removed cells", () => {
  const left = (type, hole) => {
    const ctx = sheet({
      borderInfo: stripBorders([border(type, [0, 2], [0, 2])], hole),
    });
    return sides(ctx, 0, 5, 0, 5);
  };
  const middle = { row: [1, 1], column: [1, 1] };

  test("an outline stays an outline", () => {
    expect(left("outside", middle)).toEqual(
      left("outside", { row: [9, 9], column: [9, 9] })
    );
    expect(left("outside", { row: [0, 0], column: [0, 1] })).toEqual([
      "0_2:rt",
      "1_0:l",
      "1_2:r",
      "2_0:lb",
      "2_1:b",
      "2_2:rb",
    ]);
  });

  test("inner lines stay on the cells beside the hole", () => {
    expect(left("inside", middle)).toEqual([
      "0_0:rb",
      "0_1:lrb",
      "0_2:lb",
      "1_0:rtb",
      "1_2:ltb",
      "2_0:rt",
      "2_1:lrt",
      "2_2:lt",
    ]);
  });
});

describe("drawing", () => {
  const draw = (ctx, scroll = {}) => {
    const element = document.createElement("canvas");
    const pens = [];
    const target = element.getContext("2d");
    let path = [];
    let dash = [];
    target.setLineDash = (value) => {
      dash = value;
    };
    target.beginPath = () => {
      path = [];
    };
    target.moveTo = (x, y) => path.push([x, y]);
    target.lineTo = (x, y) => path.push([x, y]);
    target.stroke = () => {
      pens.push({
        path,
        dash,
        width: target.lineWidth,
        color: target.strokeStyle,
      });
    };
    new Canvas(element, ctx).drawMain({
      scrollWidth: 0,
      scrollHeight: 0,
      ...scroll,
    });
    return pens.filter((pen) => pen.color === "#ff0000");
  };

  test("a double line is two lines, medium and thick ones are wider", () => {
    const lines = (style) =>
      draw(sheet({ borderInfo: [border("bottom", [1, 1], [1, 1], style)] }));
    const [thin] = lines("1");
    expect(thin.width).toBe(1);
    const y = thin.path[0][1];
    const [double] = lines("7");
    expect(double.path.map((p) => p[1])).toEqual([y - 1, y - 1, y + 1, y + 1]);
    expect(lines("8")[0].width).toBe(2);
    expect(lines("13")[0].width).toBe(3);
    expect(lines("0")).toEqual([]);
  });

  test("an unknown or missing style is a thin line", () => {
    ["99", null, "x"].forEach((style) => {
      const ctx = sheet({ borderInfo: [border("top", [1, 1], [1, 1], style)] });
      expect(draw(ctx).map((pen) => pen.width)).toEqual([1]);
    });
  });

  test("the diagonal of a merged area that ends out of view", () => {
    const merge = { "1_1": { r: 1, c: 1, rs: 30, cs: 2 } };
    const ctx = sheet({
      merge,
      borderInfo: [border("slash", [1, 1], [1, 1])],
    });
    for (let r = 1; r < 31; r += 1) {
      for (let c = 1; c < 3; c += 1) {
        ctx.luckysheetfile[0].data[r][c] = { mc: { r: 1, c: 1 } };
      }
    }
    ctx.luckysheetfile[0].data[1][1] = { mc: merge["1_1"] };
    const [start] = draw(ctx);
    expect(start.path).toHaveLength(2);
    const [scrolled] = draw(ctx, { scrollHeight: 200 });
    expect(scrolled.path.map((p) => p[1])).toEqual(
      start.path.map((p) => p[1] - 200)
    );
  });

  test("the original borders of an imported sheet", () => {
    const ctx = sheet({ sourceBorders: true });
    ctx.luckysheetfile[0].data[1][1] = {
      v: 1,
      sourceBorder: { l: { color: "#f00", style: "1" } },
    };
    expect(draw(ctx)).toHaveLength(1);
  });
});

test("the column header marks columns hidden after a visible one", () => {
  const line = (colhidden) => {
    const ctx = sheet({ colhidden });
    const element = document.createElement("canvas");
    const target = element.getContext("2d");
    const xs = [];
    target.moveTo = (x) => xs.push(x);
    new Canvas(element, ctx).drawColumnHeader(0, 700, 46);
    return xs;
  };
  const edge = 70 + 46 - 2 + 0.5;
  expect(line({})).toContain(edge);
  expect(line({ 1: 0 })).toContain(edge - 2);
  expect(line({ 1: 0 })).not.toContain(edge);
});

test("a text runs over any number of empty columns", () => {
  const ctx = sheet({}, { rows: 1, cols: 16384 });
  ctx.visibledatacolumn = Array.from({ length: 16384 }, (_, i) => i + 1);
  const canvas = new Canvas(document.createElement("canvas"), ctx);
  const trace = canvas.cellOverflow_trace(0, 0, 1, "backward", "1", 16000);
  expect(trace).toMatchObject({ success: true, c: 15999 });
});
