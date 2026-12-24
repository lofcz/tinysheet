import { makeContext } from "../formula/helpers";
import { handleBold, handleTextBackground } from "../../src/modules/toolbar";

test.each(["=1+1", "text"])(
  "no format while %s is typed on a protected sheet",
  (text) => {
    const ctx = makeContext();
    const [sheet] = ctx.luckysheetfile;
    sheet.data[0][0] = { v: 1, lo: 0 };
    sheet.config = { authority: { sheet: 1 } };
    ctx.config = sheet.config;
    ctx.luckysheet_select_save = [{ row: [0, 0], column: [0, 0] }];
    ctx.luckysheetCellUpdate = [0, 0];
    const editor = Object.assign(document.createElement("div"), {
      innerText: text,
    });
    handleBold(ctx, editor);
    handleTextBackground(ctx, editor, "#00ff00");
    expect(sheet.data[0][0]).toEqual({ v: 1, lo: 0 });
    expect(ctx.protectionAlert).toBeTruthy();
  }
);
