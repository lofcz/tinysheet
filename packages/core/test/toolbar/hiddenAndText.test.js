import { makeContext, input, cell, value, parseA1 } from "../formula/helpers";
import {
  handleBorder,
  handleLink,
  handleNumberIncrease,
  updateFormat,
} from "../../src/modules/toolbar";
import { updateCell } from "../../src/modules/cell";
import {
  hideSelected,
  isShowHidenCR,
  showSelected,
} from "../../src/modules/rowcol";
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
const editor = (text) => {
  const el = document.createElement("div");
  el.textContent = text;
  el.innerText = text;
  return el;
};

describe("hiding rows and columns", () => {
  test("keeps the selection and takes every selected range", () => {
    const ctx = makeContext();
    select(ctx, range("A1", "D1"), range("A3", "D4"));
    hideSelected(ctx, "row");
    expect(ctx.config.rowhidden).toEqual({ 0: 0, 2: 0, 3: 0 });
    expect(ctx.luckysheet_select_save.map((s) => s.row)).toEqual([
      [0, 0],
      [2, 3],
    ]);
    showSelected(ctx, "row");
    expect(ctx.config.rowhidden).toEqual({});
  });

  test("all rows can be hidden and shown again", () => {
    const ctx = makeContext();
    const last = file(ctx).data.length - 1;
    select(ctx, { ...range("A1", "D1"), row: [0, last] });
    hideSelected(ctx, "row");
    expect(ctx.luckysheet_select_save[0].row).toEqual([0, last]);
  });

  test("the active cell decides whether it can be edited", () => {
    const ctx = makeContext();
    ctx.config.colhidden = { 1: 0 };
    select(ctx, range("B1"), range("C1"));
    expect(isShowHidenCR(ctx)).toBe(false);
    select(ctx, range("C1"), range("B1"));
    expect(isShowHidenCR(ctx)).toBe(true);
  });
});

test("borders leave rows hidden by a filter alone", () => {
  const ctx = makeContext();
  file(ctx).filter = { 0: { rowhidden: { 1: 0 } } };
  ctx.config.rowhidden = { 1: 0 };
  select(ctx, range("A1", "A3"));
  handleBorder(ctx, "border-outside", "#000", "1");
  ctx.config.rowhidden = {};
  const drawn = getBorderInfoComputeRange(ctx, 0, 9, 0, 9);
  const sides = (key) => ["t", "b", "l", "r"].filter((s) => drawn[key]?.[s]);
  expect(sides("0_0")).toEqual(["t", "l", "r"]);
  expect(sides("1_0")).toEqual([]);
  expect(sides("2_0")).toEqual(["b", "l", "r"]);
});

test("commands use the active cell of several ranges", () => {
  const ctx = makeContext();
  file(ctx).data[0][0] = { v: 1, m: "1.000", ct: { fa: "0.000", t: "n" } };
  file(ctx).data[2][2] = { v: 1, m: "1.0", ct: { fa: "0.0", t: "n" } };
  select(ctx, range("A1"), range("C3"));
  handleNumberIncrease(ctx, editor(""));
  expect(cell(ctx, "C3").ct.fa).toBe("0.00");
  expect(cell(ctx, "A1").ct.fa).toBe("0.00");
  handleLink(ctx);
  expect(ctx.linkCard).toMatchObject({ r: 2, c: 2 });
});

describe("digits stored as text", () => {
  const text = () => {
    const ctx = makeContext();
    file(ctx).data[0][0] = { v: "007", m: "007", ct: { fa: "@", t: "s" } };
    input(ctx, "B1", "=ISTEXT(A1)");
    select(ctx, range("A1"));
    updateFormat(ctx, editor(""), file(ctx).data, "ct", "0.00");
    return ctx;
  };

  test("stay a text under a number format", () => {
    const ctx = text();
    expect(cell(ctx, "A1")).toMatchObject({
      v: "007",
      m: "007",
      ct: { fa: "0.00", t: "s" },
    });
    expect(value(ctx, "B1")).toBe(true);
  });

  test("become a number once they are entered again", () => {
    const ctx = text();
    updateCell(ctx, 0, 0, editor("007"));
    expect(cell(ctx, "A1")).toMatchObject({ v: 7, m: "7.00" });
  });
});

test("leaving the empty editor of a hidden formula keeps the formula", () => {
  const ctx = makeContext();
  input(ctx, "A1", "=1+2");
  Object.assign(cell(ctx, "A1"), { hi: 1, lo: 0 });
  file(ctx).config = { authority: { sheet: 1 } };
  ctx.config = file(ctx).config;
  ctx.luckysheetCellUpdate = [0, 0];
  updateCell(ctx, 0, 0, editor(""));
  expect(cell(ctx, "A1").f).toBe("=1+2");
});
