import { makeContext, cell, parseA1 } from "../formula/helpers";
import {
  handleClearFormat,
  handleFormatPainter,
  updateFormat,
} from "../../src/modules/toolbar";
import { pasteHandlerOfPaintModel } from "../../src/modules/selection";
import { removeHyperlink } from "../../src/modules/hyperlink";
import { clearCFRules } from "../../src/modules/cfManage";
import { getBorderInfoComputeRange } from "../../src/modules/border";

const range = (from, to = from) => {
  const a = parseA1(from);
  const b = parseA1(to);
  return {
    row: [a.r, b.r],
    column: [a.c, b.c],
    row_focus: a.r,
    column_focus: a.c,
  };
};
const file = (ctx) => ctx.luckysheetfile[0];
const select = (ctx, ...ranges) => {
  ctx.luckysheet_select_save = ranges;
};
const outline = (from, to) => ({
  rangeType: "range",
  borderType: "border-all",
  color: "#000",
  style: "1",
  range: [range(from, to)],
});
const rule = (from, to, formula) => ({
  type: "default",
  conditionName: "formula",
  conditionValue: [formula],
  cellrange: [range(from, to)],
  format: { cellColor: "#f00" },
});
const bordered = (ctx) =>
  Object.entries(getBorderInfoComputeRange(ctx, 0, 9, 0, 9))
    .filter(([, b]) => b.l || b.r || b.t || b.b)
    .map(([key]) => key)
    .sort();
const filter = (ctx, rows) => {
  const rowhidden = Object.fromEntries(rows.map((r) => [r, 0]));
  file(ctx).filter = { 0: { rowhidden } };
  ctx.config.rowhidden = { ...rowhidden };
};

describe("Clear Formats", () => {
  test("clears conditional formats of the cells", () => {
    const ctx = makeContext();
    file(ctx).luckysheet_conditionformat_save = [rule("A1", "A4", "=A1>5")];
    select(ctx, range("A1", "A2"));
    handleClearFormat(ctx);
    const [left] = file(ctx).luckysheet_conditionformat_save;
    expect(left.cellrange).toEqual([{ row: [2, 3], column: [0, 0] }]);
    // written for the new first cell
    expect(left.conditionValue).toEqual(["=A3>5"]);
  });

  test("splits merged areas", () => {
    const ctx = makeContext();
    const mc = { r: 0, c: 0, rs: 1, cs: 2 };
    ctx.config.merge = { "0_0": mc };
    file(ctx).data[0][0] = { v: 1, bl: 1, mc };
    file(ctx).data[0][1] = { mc: { r: 0, c: 0 } };
    select(ctx, range("A1", "B1"));
    handleClearFormat(ctx);
    expect(ctx.config.merge).toEqual({});
    expect(cell(ctx, "A1")).toEqual({ v: 1 });
    expect(cell(ctx, "B1")).toEqual({});
  });

  test("clears rows hidden by hand, not rows a filter hides", () => {
    const ctx = makeContext();
    ctx.config.borderInfo = [outline("A1", "A4")];
    file(ctx).luckysheet_conditionformat_save = [rule("A1", "A4", "=A1>5")];
    for (let r = 0; r < 4; r += 1) file(ctx).data[r][0] = { v: r, bl: 1 };
    filter(ctx, [1]);
    ctx.config.rowhidden[2] = 0;
    select(ctx, range("A1", "A4"));
    handleClearFormat(ctx);
    expect(["A1", "A2", "A3", "A4"].map((a) => cell(ctx, a).bl)).toEqual([
      undefined,
      1,
      undefined,
      undefined,
    ]);
    ctx.config.rowhidden = {};
    expect(bordered(ctx)).toEqual(["1_0"]);
    expect(file(ctx).luckysheet_conditionformat_save).toMatchObject([
      {
        cellrange: [{ row: [1, 1], column: [0, 0] }],
        conditionValue: ["=A2>5"],
      },
    ]);
  });
});

test("Remove Hyperlink clears borders and conditional formats of the cell", () => {
  const ctx = makeContext();
  file(ctx).data[0][0] = { v: "x", m: "x", hl: { r: 0, c: 0, id: "id_1" } };
  file(ctx).hyperlink = { "0_0": { linkType: "webpage", linkAddress: "a.b" } };
  ctx.config.borderInfo = [outline("A1"), outline("C3")];
  file(ctx).luckysheet_conditionformat_save = [rule("A1", "A1", "=A1>5")];
  removeHyperlink(ctx, 0, 0);
  expect(cell(ctx, "A1")).toEqual({ v: "x", m: "x" });
  expect(bordered(ctx)).toEqual(["2_2"]);
  expect(file(ctx).luckysheet_conditionformat_save).toEqual([]);
});

test("Clear Rules of the first cells keeps the formula of the others", () => {
  const ctx = makeContext();
  file(ctx).luckysheet_conditionformat_save = [rule("B2", "B9", "=$A2>B$1")];
  select(ctx, range("B2", "B4"));
  clearCFRules(ctx, "selection");
  expect(file(ctx).luckysheet_conditionformat_save[0].conditionValue).toEqual([
    "=$A5>B$1",
  ]);
});

test("formatting reaches rows hidden by hand, not rows a filter hides", () => {
  const ctx = makeContext();
  filter(ctx, [1]);
  ctx.config.rowhidden[2] = 0;
  select(ctx, range("A1", "A3"));
  const input = document.createElement("div");
  input.innerText = "";
  ctx.luckysheetCellUpdate = [];
  updateFormat(ctx, input, file(ctx).data, "bl", 1);
  updateFormat(ctx, input, file(ctx).data, "ct", "0.00");
  expect(["A1", "A2", "A3"].map((a) => cell(ctx, a)?.bl)).toEqual([
    1,
    undefined,
    1,
  ]);
  expect(cell(ctx, "A3").ct.fa).toBe("0.00");
  expect(cell(ctx, "A2")).toBeNull();
});

describe("Format Painter", () => {
  const paint = (ctx, from, to) => {
    select(ctx, from);
    handleFormatPainter(ctx);
    select(ctx, to);
    pasteHandlerOfPaintModel(ctx, ctx.luckysheet_copy_save);
  };

  test("does not copy data validation", () => {
    const ctx = makeContext();
    const kept = { type: "dropdown", value1: "x,y" };
    file(ctx).dataVerification = {
      "0_0": { type: "dropdown", value1: "a,b" },
      "2_0": kept,
    };
    file(ctx).data[0][0] = { v: 1, bl: 1 };
    paint(ctx, range("A1"), range("A2", "A3"));
    expect(cell(ctx, "A2").bl).toBe(1);
    expect(Object.keys(file(ctx).dataVerification)).toEqual(["0_0", "2_0"]);
    expect(file(ctx).dataVerification["2_0"]).toEqual(kept);
  });

  test("replaces every format of the cell", () => {
    const ctx = makeContext();
    file(ctx).data[0][0] = { v: 1, bl: 1, ind: 2 };
    file(ctx).data[1][0] = { v: 2, it: 1, rt: 45, sk: 1, tr: "1" };
    paint(ctx, range("A1"), range("A2"));
    const { v, bl, ind, it, rt, sk, tr } = cell(ctx, "A2");
    expect({ v, bl, ind }).toEqual({ v: 2, bl: 1, ind: 2 });
    expect([it, rt, sk, tr]).toEqual([
      undefined,
      undefined,
      undefined,
      undefined,
    ]);
  });

  test("replaces borders and conditional formats", () => {
    const ctx = makeContext();
    ctx.config.borderInfo = [outline("C3", "C4")];
    file(ctx).luckysheet_conditionformat_save = [
      rule("A1", "A9", "=B1>5"),
      rule("C3", "C3", "=TRUE"),
    ];
    paint(ctx, range("A2"), range("C3"));
    expect(bordered(ctx)).toEqual(["3_2"]);
    const rules = file(ctx).luckysheet_conditionformat_save;
    expect(rules).toHaveLength(2);
    expect(rules[1]).toMatchObject({
      cellrange: [{ row: [2, 2], column: [2, 2] }],
      conditionValue: ["=D3>5"],
    });
  });

  test("covers exactly the selection, one cell takes the whole block", () => {
    const formats = (to) => {
      const ctx = makeContext();
      file(ctx).data[0][0] = { v: 1, bl: 1 };
      file(ctx).data[1][0] = { v: 1, it: 1 };
      paint(ctx, range("A1", "A2"), to);
      return ["C1", "C2", "C3", "C4"].map((a) => {
        const { bl, it } = cell(ctx, a) ?? {};
        return (bl ? "b" : "") + (it ? "i" : "");
      });
    };
    expect(formats(range("C1", "C3"))).toEqual(["b", "i", "b", ""]);
    expect(formats(range("C1"))).toEqual(["b", "i", "", ""]);
  });

  test("formats the parts of a rich text", () => {
    const ctx = makeContext();
    file(ctx).data[0][0] = { v: 1, fc: "#00f" };
    file(ctx).data[1][0] = {
      ct: {
        fa: "General",
        t: "inlineStr",
        s: [{ v: "a", fc: "#f00" }, { v: "b" }],
      },
    };
    paint(ctx, range("A1"), range("A2"));
    expect(cell(ctx, "A2").ct.s).toEqual([
      { v: "a", fc: "#00f" },
      { v: "b", fc: "#00f" },
    ]);
  });
});
