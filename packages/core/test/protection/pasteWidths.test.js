import { input, makeContext, value } from "../formula/helpers";
import { copy, mockClipboard, select } from "../clipboard/helpers";
import { handlePasteSpecial } from "../../src/events/paste";
import { saveHyperlink } from "../../src/modules/hyperlink";
import { protectSheet } from "../../src/modules/protection";
import "../../src";

beforeEach(mockClipboard);

test("pasting column widths takes the permission to format columns", () => {
  ["columnWidths", "allUsingSourceColumnWidths"].forEach((paste) => {
    [undefined, 1].forEach((formatColumns) => {
      const ctx = makeContext();
      const [file] = ctx.luckysheetfile;
      input(ctx, "A1", "1");
      file.data[0][2] = { lo: 0 };
      ctx.config = { columnlen: { 0: 200 } };
      file.config = ctx.config;
      copy(ctx, "A1");
      protectSheet(ctx, "id_1", {});
      ctx.config = file.config;
      if (formatColumns) ctx.config.authority.formatColumns = 1;
      select(ctx, "C1");
      expect(handlePasteSpecial(ctx, { paste })).toBe(!!formatColumns);
      expect(ctx.config.columnlen[2]).toBe(formatColumns ? 200 : undefined);
      expect(!!ctx.protectionAlert).toBe(!formatColumns);
    });
  });
});

test("the text of a link does not replace a value of a data table", () => {
  const ctx = makeContext();
  input(ctx, "B3", "1");
  ctx.luckysheetfile[0].dataTables = [
    {
      id: "t",
      range: { row: [1, 3], column: [0, 2] },
      rowInput: { r: 8, c: 0 },
      colInput: { r: 9, c: 0 },
    },
  ];
  saveHyperlink(ctx, 2, 1, "text", "webpage", "example.com");
  expect(value(ctx, "B3")).toBe(1);
  expect(ctx.warnDialog).toBeTruthy();
  expect(ctx.luckysheetfile[0].hyperlink).toBeUndefined();
  saveHyperlink(ctx, 2, 1, "1", "webpage", "example.com");
  expect(ctx.luckysheetfile[0].hyperlink["2_1"]).toBeDefined();
});
