import { cell, input, makeContext, value, values } from "../formula/helpers";
import { mockClipboard, select } from "./helpers";
import { pasteClipboardContent, handlePaste } from "../../src/events/paste";
import { parseTsv, parseTsvFields } from "../../src/modules/clipboard";
import { selectionCache } from "../../src/modules/selection";
import { protectSheet } from "../../src/modules/protection";

beforeEach(mockClipboard);

const pasteText = (ctx, at, text, html = "") => {
  select(ctx, at);
  pasteClipboardContent(ctx, html, text);
};

test("text pasted over a spilled value blocks the spill", () => {
  const ctx = makeContext();
  input(ctx, "A1", "=SEQUENCE(3)");
  pasteText(ctx, "A2", "x");
  expect(values(ctx, "A1", "A3").flat()).toEqual(["#SPILL!", "x", undefined]);
});

test("text replaces a picture", () => {
  const ctx = makeContext();
  ctx.luckysheetfile[0].data[0][0] = { img: { src: "data:x" }, v: "", m: "" };
  pasteText(ctx, "A1", "hello");
  expect(cell(ctx, "A1").img).toBeUndefined();
  expect(value(ctx, "A1")).toBe("hello");
});

test("a table leaves the notes of the cells", () => {
  const ctx = makeContext();
  input(ctx, "A1", "x");
  const ps = { value: "note", isShow: false };
  cell(ctx, "A1").ps = ps;
  pasteText(ctx, "A1", "a", "<table><tr><td>a</td></tr></table>");
  expect(cell(ctx, "A1")).toMatchObject({ v: "a", ps });
});

test("uneven lines empty the cells of the block and add none", () => {
  const ctx = makeContext();
  input(ctx, "B1", "old");
  input(ctx, "B2", "old");
  pasteText(ctx, "A1", "a\nb\tc\t\t\t\t\t\t\t\t\t\t\t\n\t");
  expect(values(ctx, "A1", "B2")).toEqual([
    ["a", undefined],
    ["b", "c"],
  ]);
  const { data } = ctx.luckysheetfile[0];
  expect([data.length, data[0].length]).toEqual([12, 8]);
  expect(ctx.luckysheet_select_save[0]).toMatchObject({
    row: [0, 2],
    column: [0, 7],
  });
  expect(parseTsvFields("a\nb\tc")).toEqual([["a"], ["b", "c"]]);
  expect(parseTsv("a\nb\tc")).toEqual([
    ["a", ""],
    ["b", "c"],
  ]);
});

test("a block wider than a sheet is not pasted", () => {
  const ctx = makeContext();
  pasteText(ctx, "A1", `${"\t".repeat(17000)}y`);
  expect(ctx.luckysheetfile[0].data[0].length).toBe(8);
});

describe("the paste event", () => {
  const event = (text) => ({
    preventDefault: jest.fn(),
    clipboardData: {
      getData: (type) => (type === "text/plain" ? text : ""),
      files: [],
    },
  });

  test("a refused paste is not caught up in the next entry", () => {
    const ctx = makeContext();
    input(ctx, "A1", "x");
    cell(ctx, "A1").lo = 0;
    protectSheet(ctx, "id_1", {});
    ctx.luckysheetCellUpdate = [];
    select(ctx, "B1");
    selectionCache.isPasteAction = true;
    handlePaste(ctx, event("a"));
    select(ctx, "A1");
    ctx.luckysheetCellUpdate = [0, 0];
    handlePaste(ctx, event("b"));
    expect(document.execCommand).toHaveBeenLastCalledWith(
      "insertText",
      false,
      "b"
    );
    expect(ctx.luckysheetCellUpdate).toEqual([0, 0]);
  });

  test("an entry needs its own cell only", () => {
    const ctx = makeContext();
    input(ctx, "A1", "x");
    cell(ctx, "A1").lo = 0;
    protectSheet(ctx, "id_1", {});
    select(ctx, "A1", "B1");
    ctx.luckysheetCellUpdate = [0, 0];
    handlePaste(ctx, event("b"));
    expect(document.execCommand).toHaveBeenLastCalledWith(
      "insertText",
      false,
      "b"
    );
  });
});
