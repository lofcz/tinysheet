import { cell, input, makeContext, value, values } from "../formula/helpers";
import { handlePasteByClick, handlePasteSpecial } from "../../src/events/paste";
import { handleCopy } from "../../src/events/copy";
import { clipboardState } from "../../src/modules/clipboard";
import { protectSheet } from "../../src/modules/protection";
import { activate, copy, cut, mockClipboard, paste, select } from "./helpers";

beforeEach(mockClipboard);

function merge(ctx, r, c, rs, cs) {
  const { data } = ctx.luckysheetfile[0];
  ctx.config = { merge: { [`${r}_${c}`]: { r, c, rs, cs } } };
  ctx.luckysheetfile[0].config = ctx.config;
  for (let i = r; i < r + rs; i += 1) {
    for (let j = c; j < c + cs; j += 1) {
      const mc = i === r && j === c ? { r, c, rs, cs } : { r, c };
      data[i][j] = { ...data[i][j], mc };
    }
  }
}

describe("Paste Special and protected cells", () => {
  test("a block never reaches locked cells beyond the selection", () => {
    const ctx = makeContext();
    input(ctx, "A1", "1");
    input(ctx, "A2", "2");
    input(ctx, "C1", "x");
    input(ctx, "C2", "y");
    cell(ctx, "C1").lo = 0;
    copy(ctx, "A1", "A2");
    protectSheet(ctx, "id_1", {});
    select(ctx, "C1");
    expect(handlePasteSpecial(ctx, { paste: "values" })).toBe(false);
    expect(values(ctx, "C1", "C2")).toEqual([["x"], ["y"]]);
    expect(ctx.protectionAlert).toBeTruthy();
  });

  test("transposed blocks are checked where they land", () => {
    const ctx = makeContext();
    input(ctx, "A1", "1");
    input(ctx, "A2", "2");
    copy(ctx, "A1", "A2");
    ctx.config.cellReadOnly = { "0_4": 1 };
    select(ctx, "D1");
    expect(handlePasteSpecial(ctx, { transpose: true })).toBe(false);
    expect(value(ctx, "D1")).toBeUndefined();
    ctx.config.cellReadOnly = { "1_3": 1 };
    expect(handlePasteSpecial(ctx, { transpose: true })).toBe(true);
    expect(values(ctx, "D1", "E1")).toEqual([[1, 2]]);
  });
});

describe("a merged cell is one cell to paste into", () => {
  test("text is typed into it", () => {
    const ctx = makeContext();
    merge(ctx, 0, 2, 2, 2);
    clipboardState.token = "";
    activate(ctx, "id_1");
    select(ctx, "C1", "D2");
    handlePasteByClick(ctx, "abc");
    expect(cell(ctx, "C1")).toMatchObject({
      v: "abc",
      mc: { r: 0, c: 2, rs: 2, cs: 2 },
    });
    expect(ctx.config.merge["0_2"]).toBeTruthy();
    expect(ctx.luckysheet_select_save[0]).toMatchObject({
      row: [0, 1],
      column: [2, 3],
    });
  });

  test("values do not fill the covered cells", () => {
    const ctx = makeContext();
    input(ctx, "A1", "5");
    merge(ctx, 0, 2, 2, 2);
    copy(ctx, "A1");
    select(ctx, "C1", "D2");
    expect(handlePasteSpecial(ctx, { paste: "values" })).toBe(true);
    expect(values(ctx, "C1", "D2")).toEqual([
      [5, undefined],
      [undefined, undefined],
    ]);
  });

  test.each(["all", "formats"])(
    "a link leaves the covered cells (%s)",
    (paste) => {
      const ctx = makeContext();
      input(ctx, "A1", "5");
      merge(ctx, 0, 2, 2, 2);
      copy(ctx, "A1");
      select(ctx, "C1", "D2");
      expect(handlePasteSpecial(ctx, { paste, pasteLink: true })).toBe(true);
      expect(cell(ctx, "C1")).toMatchObject({ f: "=$A$1", v: 5 });
      ["D1", "C2", "D2"].forEach((a1) =>
        expect(cell(ctx, a1)).toEqual({ mc: { r: 0, c: 2 } })
      );
    }
  );
});

describe("cut", () => {
  test("a refused paste keeps the cut", () => {
    const ctx = makeContext();
    input(ctx, "A1", "1");
    cut(ctx, "A1");
    ctx.config.cellReadOnly = { "0_2": 1 };
    paste(ctx, "C1");
    expect(value(ctx, "A1")).toBe(1);
    expect(ctx.luckysheet_copy_save).toBeTruthy();
    paste(ctx, "D1");
    expect(value(ctx, "D1")).toBe(1);
    expect(value(ctx, "A1")).toBeUndefined();
  });
});

test("handleCopy tells whether it copied", () => {
  const ctx = makeContext();
  merge(ctx, 0, 0, 2, 2);
  activate(ctx, "id_1");
  select(ctx, "A1", "A2");
  expect(handleCopy(ctx)).toBe(false);
  select(ctx, "D1");
  expect(handleCopy(ctx)).toBe(true);
});

test("the result of a data table is not pasted over", () => {
  const ctx = makeContext();
  input(ctx, "A1", "9");
  ctx.luckysheetfile[0].dataTables = [
    {
      id: "t",
      range: { row: [4, 6], column: [3, 5] },
      rowInput: { r: 0, c: 0 },
    },
  ];
  copy(ctx, "A1");
  paste(ctx, "E6");
  expect(value(ctx, "E6")).toBeUndefined();
  expect(ctx.warnDialog).toBeTruthy();
});
