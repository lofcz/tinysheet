import { cell, input, makeContext, value } from "../formula/helpers";
import { select } from "../clipboard/helpers";
import { getCellEditText, updateCell } from "../../src/modules/cell";
import {
  isEditingFormula,
  pointCellWithMouse,
} from "../../src/modules/editMode";
import { finishEntry } from "../../src/modules/openEdit";
import { replaceAllMatches } from "../../src/modules/searchReplace";

function textCell(content = {}) {
  const ctx = makeContext();
  ctx.luckysheetfile[0].data[0][0] = { ct: { fa: "@", t: "s" }, ...content };
  return ctx;
}
const type = (ctx, text) =>
  updateCell(ctx, 0, 0, { innerText: text, innerHTML: text });

test("a formula typed into a text cell is text", () => {
  const ctx = textCell();
  type(ctx, "=1+1");
  expect(cell(ctx, "A1")).toEqual({
    ct: { fa: "@", t: "s" },
    v: "=1+1",
    m: "=1+1",
  });
  expect(getCellEditText(0, 0, ctx.luckysheetfile[0].data)).toBe("=1+1");
});

test("a formula a replacement makes there is text", () => {
  const ctx = textCell({ v: "x1+1", m: "x1+1" });
  select(ctx, "A1");
  expect(replaceAllMatches(ctx, "x", "=")).toBe(1);
  expect(cell(ctx, "A1").f).toBeUndefined();
  expect(value(ctx, "A1")).toBe("=1+1");
});

test("a formula replaces a text made by an apostrophe", () => {
  const ctx = makeContext();
  type(ctx, "'007");
  type(ctx, "=1+1");
  expect(cell(ctx, "A1")).toEqual({
    ct: { fa: "General", t: "n" },
    f: "=1+1",
    v: 2,
    m: "2",
  });
});

test("a number replaces it too", () => {
  const ctx = makeContext();
  type(ctx, "'007");
  type(ctx, "5");
  expect(cell(ctx, "A1")).toMatchObject({
    v: 5,
    ct: { fa: "General", t: "n" },
  });
  expect(cell(ctx, "A1").qp).toBeFalsy();
});

test("nothing is pointed at or completed while a text cell is edited", () => {
  const ctx = textCell();
  ctx.luckysheetCellUpdate = [0, 0];
  const editor = document.createElement("div");
  editor.textContent = "=sum(";
  expect(isEditingFormula(ctx, editor)).toBe(false);
  expect(pointCellWithMouse(ctx, editor, null, [2, 2])).toBe(false);
  finishEntry(ctx, editor);
  expect(editor.textContent).toBe("=sum(");
  input(ctx, "B1", "1");
  ctx.luckysheetCellUpdate = [0, 1];
  expect(isEditingFormula(ctx, editor)).toBe(true);
});
