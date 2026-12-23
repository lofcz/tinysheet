import { cell, makeContext } from "./helpers";
import { recalculateWorkbook } from "../../src/modules/names";

test("a stored spill size beyond the sheet is cleared up inside the sheet", () => {
  const ctx = makeContext();
  const [sheet] = ctx.luckysheetfile;
  sheet.data[0][0] = { f: "=1+1", v: 0, spill: { rs: 1e9, cs: 1e6 } };
  sheet.data[1][0] = { v: 5, spillFrom: { dr: 1, dc: 0 } };
  sheet.calcChain = [{ r: 0, c: 0, id: "id_1" }];
  const start = Date.now();
  recalculateWorkbook(ctx);
  expect(Date.now() - start).toBeLessThan(5000);
  expect(cell(ctx, "A1")).toMatchObject({ v: 2 });
  expect(cell(ctx, "A1").spill).toBeUndefined();
  expect(cell(ctx, "A2")).toBeNull();
});
