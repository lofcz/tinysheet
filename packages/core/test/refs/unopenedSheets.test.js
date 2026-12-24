import { makeContext } from "../formula/helpers";
import { insertRowCol } from "../../src/modules/rowcol";

test("formulas of a sheet whose cells are still in celldata follow", () => {
  const ctx = makeContext();
  const sheet = ctx.luckysheetfile[1];
  Object.assign(sheet, { data: [], row: 12, column: 8 });
  sheet.celldata = [{ r: 0, c: 0, v: { f: "=Sheet1!A1", v: 1 } }];
  insertRowCol(ctx, {
    type: "row",
    index: 0,
    count: 1,
    direction: "lefttop",
    id: "id_1",
  });
  expect(sheet.celldata[0].v.f).toBe("=Sheet1!A2");
});
