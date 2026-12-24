import { makeContext, input, cell, value } from "../formula/helpers";
import { select } from "../clipboard/helpers";
import {
  handleBold,
  handleClearFormat,
  handleFormatPainter,
  handleFreeze,
  handleLink,
  handleMerge,
  handlePercentageFormat,
} from "../../src/modules/toolbar";
import { removeHyperlink, saveHyperlink } from "../../src/modules/hyperlink";
import { groupValuesRefresh } from "../../src/modules/formula";
import {
  convertCellImageToFloating,
  convertFloatingImageToCell,
  placeImageInCell,
} from "../../src/modules/cellImageEdit";
import { setCFRules } from "../../src/modules/cfManage";

const src = "data:image/png;base64,AAAA";

function sheet(config = {}) {
  const ctx = makeContext();
  ctx.luckysheetCellUpdate = [];
  ctx.config = config;
  ctx.luckysheetfile[0].config = config;
  select(ctx, "A1");
  return ctx;
}

test("Clear Formats leaves read-only rows alone, as Bold does", () => {
  const ctx = sheet({ rowReadOnly: { 0: 1 } });
  ctx.luckysheetfile[0].data[0][0] = { v: "a", bl: 1 };
  handleBold(ctx, document.createElement("div"));
  handleClearFormat(ctx);
  expect(cell(ctx, "A1")).toEqual({ v: "a", bl: 1 });
});

test("read-only cells can be frozen and lend their formats", () => {
  const ctx = sheet({ rowReadOnly: { 1: 1 } });
  select(ctx, "B2");
  expect(handleFreeze(ctx, "freeze-row")).toBe("ok");
  handleFormatPainter(ctx);
  expect(ctx.luckysheetPaintModelOn).toBe(true);
});

test("a number format keeps TRUE and errors what they are", () => {
  const ctx = sheet();
  input(ctx, "A1", "TRUE");
  input(ctx, "A2", "#N/A");
  select(ctx, "A1", "A2");
  handlePercentageFormat(ctx, document.createElement("div"));
  expect(cell(ctx, "A1").ct).toEqual({ fa: "0%", t: "b" });
  expect(cell(ctx, "A2").ct).toEqual({ fa: "0%", t: "e" });
});

describe("links", () => {
  const save = (ctx, r, c, text) =>
    saveHyperlink(ctx, r, c, text, "webpage", "https://example.com");
  const links = (ctx) => Object.keys(ctx.luckysheetfile[0].hyperlink ?? {});

  test("a locked cell takes no link", () => {
    const ctx = sheet();
    input(ctx, "A1", "=1+1");
    ctx.luckysheetfile[0].data[0][1] = { lo: 0 };
    ctx.config.authority = { sheet: 1, insertHyperlinks: 1 };
    handleLink(ctx);
    expect(ctx.linkCard).toBeUndefined();
    expect(ctx.protectionAlert).toBeTruthy();
    save(ctx, 0, 0, "text");
    save(ctx, 0, 1, "text");
    expect(links(ctx)).toEqual(["0_1"]);
    expect(cell(ctx, "A1").f).toBe("=1+1");
  });

  test("the cell of the link counts, not the selection", () => {
    const ctx = sheet({ rowReadOnly: { 0: 1 } });
    save(ctx, 0, 0, "text");
    save(ctx, 1, 0, "text");
    expect(links(ctx)).toEqual(["1_0"]);
    select(ctx, "A2");
    ctx.luckysheetfile[0].hyperlink["0_0"] = { linkType: "webpage" };
    removeHyperlink(ctx, 0, 0);
    expect(links(ctx).sort()).toEqual(["0_0", "1_0"]);
    select(ctx, "A1");
    removeHyperlink(ctx, 1, 0);
    expect(links(ctx)).toEqual(["0_0"]);
  });

  test("formulas follow the text of a link", () => {
    const ctx = sheet();
    input(ctx, "A1", "5");
    input(ctx, "B1", "=LEN(A1)");
    save(ctx, 0, 0, "hello");
    groupValuesRefresh(ctx);
    expect(value(ctx, "B1")).toBe(5);
    expect(cell(ctx, "A1").ct.t).toBe("g");
  });
});

test("pictures change place only where objects can be edited", () => {
  const ctx = sheet({ authority: { sheet: 1 } });
  ctx.luckysheetfile[0].data[0][0] = { lo: 0 };
  ctx.luckysheetfile[0].data[1][0] = { lo: 0 };
  const image = { id: "i", src, left: 0, top: 0, width: 10, height: 10 };
  ctx.insertedImgs = [image];
  expect(convertFloatingImageToCell(ctx, "i")).toBeNull();
  expect(ctx.insertedImgs).toEqual([image]);
  expect(placeImageInCell(ctx, 1, 0, { src })).toBe(true);
  expect(convertCellImageToFloating(ctx, 1, 0)).toBeNull();
  expect(cell(ctx, "A2").img).toBeTruthy();
});

test("conditional formats follow the protection of their sheet", () => {
  const ctx = sheet();
  ctx.luckysheetfile[1].config = { authority: { sheet: 1 } };
  expect(setCFRules(ctx, [], "id_2")).toBe(false);
  ctx.currentSheetId = "id_2";
  ctx.config = ctx.luckysheetfile[1].config;
  expect(setCFRules(ctx, [], "id_1")).toBe(true);
  ctx.allowEdit = false;
  expect(setCFRules(ctx, [], "id_1")).toBe(false);
});

test("a protected sheet keeps its merged areas when formats are cleared", () => {
  const mc = { r: 0, c: 0, rs: 1, cs: 2 };
  const ctx = sheet({
    merge: { "0_0": mc },
    authority: { sheet: 1, formatCells: 1 },
  });
  ctx.luckysheetfile[0].data[0][0] = { v: "a", bl: 1, mc };
  ctx.luckysheetfile[0].data[0][1] = { mc: { r: 0, c: 0 } };
  select(ctx, "A1", "B1");
  handleMerge(ctx, "merge-cancel");
  handleClearFormat(ctx);
  expect(cell(ctx, "A1")).toEqual({ v: "a", mc });
  expect(ctx.config.merge).toEqual({ "0_0": mc });
});
