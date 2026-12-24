import { cell, makeContext } from "../formula/helpers";
import {
  applyCellStyle,
  applyFormatCells,
} from "../../src/modules/formatCells";
import { handleClearFormat } from "../../src/modules/toolbar";

// Excel: Format Cells has no Protection tab while the sheet is protected
test.each([
  [
    "Format Cells",
    (ctx) => applyFormatCells(ctx, { locked: false, hidden: false, bl: true }),
  ],
  ["Normal style", (ctx) => applyCellStyle(ctx, "normal")],
  ["Clear Formats", (ctx) => handleClearFormat(ctx)],
])("a protected sheet keeps what is locked and hidden: %s", (_name, run) => {
  const make = (sheet) => {
    const ctx = makeContext();
    const { data } = ctx.luckysheetfile[0];
    data[0][0] = { v: 1, f: "=1", hi: 1 };
    data[0][1] = { v: 2, lo: 0 };
    ctx.config = { authority: { sheet, formatCells: 1 } };
    ctx.luckysheetfile[0].config = ctx.config;
    ctx.luckysheetCellUpdate = [];
    ctx.luckysheet_select_save = [{ row: [0, 0], column: [0, 1] }];
    run(ctx);
    return ctx;
  };
  const kept = make(1);
  expect(cell(kept, "A1")).toMatchObject({ f: "=1", hi: 1 });
  expect(cell(kept, "A1").lo).toBeUndefined();
  expect(cell(kept, "B1").lo).toBe(0);
  expect(cell(make(0), "A1").hi).toBeUndefined();
});
