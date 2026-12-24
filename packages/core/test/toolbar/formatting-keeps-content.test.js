import _ from "lodash";
import { makeContext, input, cell, parseA1 } from "../formula/helpers";
import {
  autoSelectionFormula,
  handleClearFormat,
  handleFormatPainter,
  updateFormat,
} from "../../src/modules/toolbar";
import { pasteHandlerOfPaintModel } from "../../src/modules/selection";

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
const rich = () => ({
  ct: {
    fa: "General",
    t: "inlineStr",
    s: [
      { v: "a", bl: 1 },
      { v: "b", fc: "#ff0000" },
    ],
  },
});
const data = (ctx) => ctx.luckysheetfile[0].data;

describe("clear formats", () => {
  test("clears every selected range of a sheet without borders", () => {
    const ctx = makeContext();
    data(ctx)[0][0] = { v: 1, bl: 1 };
    data(ctx)[2][2] = { v: 2, bl: 1 };
    ctx.luckysheet_select_save = [range("A1"), range("C3")];
    handleClearFormat(ctx);
    expect(cell(ctx, "A1")).toEqual({ v: 1 });
    expect(cell(ctx, "C3")).toEqual({ v: 2 });
  });

  test("keeps notes, links and pictures", () => {
    const ctx = makeContext();
    const kept = {
      v: "x",
      ps: { value: "note" },
      hl: { r: 0, c: 0, id: "id_1" },
      img: { src: "data:image/png;base64,AA==" },
      qp: 1,
    };
    data(ctx)[0][0] = { ...kept, bg: "#ff0000", un: 1 };
    ctx.luckysheet_select_save = [range("A1")];
    handleClearFormat(ctx);
    expect(cell(ctx, "A1")).toEqual(kept);
  });

  test.each([
    ["a date", { v: 45306, m: "2024-01-15" }, "yyyy-mm-dd", "d", "45306", "n"],
    ["a percentage", { v: 0.5, m: "50%" }, "0%", "n", "0.5", "n"],
    ["text", { v: "0123", m: "0123" }, "@", "s", "0123", "s"],
    ["a logical", { v: true, m: "TRUE" }, "0.00", "b", "TRUE", "b"],
  ])("shows %s in the General format", (_name, own, fa, t, m, type) => {
    const ctx = makeContext();
    data(ctx)[0][0] = { ...own, f: "=B1", ct: { fa, t } };
    ctx.luckysheet_select_save = [range("A1")];
    handleClearFormat(ctx);
    expect(cell(ctx, "A1")).toEqual({
      v: own.v,
      m,
      f: "=B1",
      ct: { fa: "General", t: type },
    });
  });

  test("clears the formats inside rich text", () => {
    const ctx = makeContext();
    data(ctx)[0][0] = rich();
    ctx.luckysheet_select_save = [range("A1")];
    handleClearFormat(ctx);
    expect(cell(ctx, "A1").ct.s).toEqual([{ v: "ab" }]);
  });
});

describe("number formats", () => {
  const format = (ctx, from, to, fa) => {
    ctx.luckysheet_select_save = [range(from, to)];
    updateFormat(ctx, document.createElement("div"), data(ctx), "ct", fa);
  };

  test("keep the text of rich text cells", () => {
    const ctx = makeContext();
    data(ctx)[0][0] = rich();
    format(ctx, "A1", "A1", "0.00");
    expect(cell(ctx, "A1").ct).toEqual({ ...rich().ct, fa: "0.00" });
  });

  test("leave blank cells blank", () => {
    const ctx = makeContext();
    data(ctx)[0][0] = { bl: 1 };
    format(ctx, "A1", "B1", "0.00");
    expect(cell(ctx, "A1").m ?? "").toBe("");
    expect(cell(ctx, "B1").m ?? "").toBe("");
  });
});

describe("format painter", () => {
  const paint = (ctx, from, to) => {
    ctx.luckysheet_select_save = [range(from)];
    handleFormatPainter(ctx);
    ctx.luckysheet_select_save = [range(to)];
    pasteHandlerOfPaintModel(ctx, ctx.luckysheet_copy_save);
  };

  test("the validation of other cells stays", () => {
    const ctx = makeContext();
    const dataVerification = { "5_5": { type: "dropdown", value1: "a,b" } };
    ctx.luckysheetfile[0].dataVerification = dataVerification;
    data(ctx)[0][0] = { v: 1, bl: 1 };
    paint(ctx, "A1", "B2");
    expect(cell(ctx, "B2").bl).toBe(1);
    expect(ctx.luckysheetfile[0].dataVerification).toEqual(dataVerification);
  });

  test("paints a validated cell onto a sheet without validation", () => {
    const ctx = makeContext();
    data(ctx)[0][0] = { v: 1, bl: 1 };
    ctx.luckysheetfile[0].dataVerification = {
      "0_0": { type: "dropdown", value1: "a,b" },
    };
    ctx.luckysheet_select_save = [range("A1")];
    handleFormatPainter(ctx);
    ctx.currentSheetId = "id_2";
    ctx.luckysheet_select_save = [range("B2")];
    pasteHandlerOfPaintModel(ctx, ctx.luckysheet_copy_save);
    expect(cell(ctx, "B2", "id_2").bl).toBe(1);
  });

  test("notes, links and pictures are not formats", () => {
    const ctx = makeContext();
    data(ctx)[0][0] = {
      v: 1,
      bl: 1,
      ps: { value: "note" },
      hl: { r: 0, c: 0, id: "id_1" },
      img: { src: "data:image/png;base64,AA==" },
      qp: 1,
    };
    data(ctx)[1][1] = { v: "x" };
    paint(ctx, "A1", "B2");
    expect(cell(ctx, "B2")).toMatchObject({ v: "x", bl: 1 });
    expect(_.pick(cell(ctx, "B2"), ["ps", "hl", "img", "qp"])).toEqual({});
  });

  test("can be turned off on another sheet", () => {
    const ctx = makeContext();
    ctx.luckysheet_select_save = [range("A1")];
    handleFormatPainter(ctx);
    ctx.currentSheetId = "id_2";
    handleFormatPainter(ctx);
    expect(ctx.luckysheetPaintModelOn).toBe(false);
    expect(ctx.luckysheet_copy_save.dataSheetId).toBe("");
  });
});

describe("AutoSum", () => {
  test("of numbers down to the last row of the grid", () => {
    const ctx = makeContext({ rows: 3, cols: 3 });
    ["A1", "A2", "A3"].forEach((a) => input(ctx, a, "1"));
    ctx.luckysheet_select_save = [range("A1", "A3")];
    const el = document.createElement("div");
    expect(() => autoSelectionFormula(ctx, el, el, "SUM", {})).not.toThrow();
    ["A3", "B3", "C3"].forEach((a) => input(ctx, a, "1"));
    ctx.luckysheet_select_save = [range("A3", "C3")];
    autoSelectionFormula(ctx, el, el, "SUM", {});
    expect(data(ctx)[2]).toHaveLength(3);
  });
});
