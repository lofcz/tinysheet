import { makeContext } from "../formula/helpers";
import { select } from "../clipboard/helpers";
import {
  deleteRowCol,
  hideSelected,
  insertRowCol,
  showSelected,
} from "../../src/modules/rowcol";

const readOnly = (ctx) => Object.keys(ctx.config.cellReadOnly);

test("read-only cells stay read-only when rows and columns change", () => {
  const ctx = makeContext();
  ctx.config = { cellReadOnly: { "2_1": 1 } };
  ctx.luckysheetfile[0].config = ctx.config;
  const insert = (type, index, direction) =>
    insertRowCol(ctx, { type, index, count: 2, direction, id: "id_1" });
  insert("row", 2, "lefttop");
  insert("row", 4, "rightbottom");
  insert("column", 0, "lefttop");
  expect(readOnly(ctx)).toEqual(["4_3"]);
  deleteRowCol(ctx, { type: "row", start: 0, end: 1, id: "id_1" });
  deleteRowCol(ctx, { type: "column", start: 0, end: 0, id: "id_1" });
  expect(readOnly(ctx)).toEqual(["2_2"]);
  expect(() =>
    deleteRowCol(ctx, { type: "row", start: 1, end: 2, id: "id_1" })
  ).toThrow("readOnly");
});

test("Unhide leaves filtered rows, a read-only workbook changes nothing", () => {
  const ctx = makeContext();
  ctx.config = { rowhidden: { 1: 0, 2: 0 } };
  const [file] = ctx.luckysheetfile;
  file.config = ctx.config;
  file.filter = { 0: { rowhidden: { 1: 0 } } };
  select(ctx, "A1", "A4");
  showSelected(ctx, "row");
  expect(Object.keys(ctx.config.rowhidden)).toEqual(["1"]);
  ctx.allowEdit = false;
  hideSelected(ctx, "column");
  expect(ctx.config.colhidden).toBeUndefined();
});
