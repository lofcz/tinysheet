import { input, makeContext, value, values } from "../formula/helpers";
import {
  activate,
  copy,
  cut,
  mockClipboard,
  paste,
  select,
  written,
} from "./helpers";
import { deleteRowCol, insertRowCol } from "../../src/modules/rowcol";
import { deleteSheet } from "../../src/modules/sheet";
import { handlePasteByClick } from "../../src/events/paste";

beforeEach(mockClipboard);

const list = () => {
  const ctx = makeContext();
  [1, 2, 3, 4, 5, 6, 7].forEach((i) => input(ctx, `A${i}`, `v${i}`));
  return ctx;
};
const insertRow = (ctx, index) =>
  insertRowCol(ctx, {
    type: "row",
    index,
    count: 1,
    direction: "lefttop",
    id: "id_1",
  });
const deleteRows = (ctx, start, end = start) =>
  deleteRowCol(ctx, { type: "row", start, end, id: "id_1" });

describe("copied cells are followed as rows come and go", () => {
  test.each([
    ["insert", 5],
    ["delete", 3],
  ])("%s above", (op, row) => {
    [copy, cut].forEach((take) => {
      const ctx = list();
      take(ctx, "A5");
      if (op === "insert") insertRow(ctx, 0);
      else deleteRows(ctx, 0);
      expect(ctx.luckysheet_selection_range).toEqual([
        { row: [row, row], column: [0, 0] },
      ]);
      paste(ctx, "C1");
      expect(value(ctx, "C1")).toBe("v5");
      expect(value(ctx, `A${row + 1}`)).toBe(take === cut ? undefined : "v5");
    });
  });

  test("a deleted copy is pasted as it was, a deleted cut not at all", () => {
    let ctx = list();
    copy(ctx, "A4", "A5");
    deleteRows(ctx, 4);
    expect(ctx.luckysheet_selection_range).toEqual([]);
    paste(ctx, "C1");
    expect(values(ctx, "C1", "C2").flat()).toEqual(["v4", "v5"]);

    ctx = list();
    cut(ctx, "A4", "A5");
    deleteRows(ctx, 4);
    paste(ctx, "C1");
    expect(value(ctx, "C1")).toBeUndefined();
    expect(value(ctx, "A4")).toBe("v4");
  });

  test("rows inserted into the copy, or its sheet deleted", () => {
    const ctx = list();
    copy(ctx, "A1", "A2");
    insertRow(ctx, 1);
    paste(ctx, "C1");
    expect(values(ctx, "C1", "C3").flat()).toEqual(["v1", "v2", undefined]);

    copy(ctx, "A1");
    activate(ctx, "id_2");
    deleteSheet(ctx, "id_1");
    expect(ctx.luckysheet_copy_save).toBeUndefined();
    select(ctx, "B2");
    handlePasteByClick(ctx, written.text);
    expect(value(ctx, "B2", "id_2")).toBe("v1");
  });

  test("the painter ends with its cells", () => {
    const ctx = list();
    copy(ctx, "A5");
    ctx.luckysheetPaintModelOn = true;
    deleteRows(ctx, 4);
    expect(ctx.luckysheetPaintModelOn).toBe(false);
  });
});
