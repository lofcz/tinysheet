import { makeContext, input, value } from "../formula/helpers";
import {
  calculateNow,
  calculateSheet,
  setCalcSettings,
} from "../../src/modules/calculation";
import { createDataTable } from "../../src/modules/whatIf";
import { goToNameRange } from "../../src/modules/names";
import { insertFunctionName } from "../../src/modules/formulaEditor";
import { createFilter } from "../../src/modules/filter";

// Microsoft, "Change formula recalculation, iteration, or precision":
// F9 also calculates the data tables that automatic calculation left out.
describe("data tables that wait for F9", () => {
  const manual = () => {
    const ctx = makeContext();
    input(ctx, "B1", "2");
    input(ctx, "B3", "=B1*10");
    input(ctx, "A4", "1");
    input(ctx, "A5", "3");
    createDataTable(ctx, {
      range: { row: [2, 4], column: [0, 1] },
      colInput: { r: 0, c: 1 },
    });
    expect(value(ctx, "B5")).toBe(30);
    setCalcSettings(ctx, { mode: "autoNoTable" });
    input(ctx, "A5", "4");
    expect(value(ctx, "B5")).toBe(30);
    return ctx;
  };

  test("are calculated by Calculate Now", () => {
    const ctx = manual();
    calculateNow(ctx);
    expect(value(ctx, "B5")).toBe(40);
  });

  test("are calculated by Calculate Sheet, on that sheet", () => {
    const ctx = manual();
    calculateSheet(ctx, "id_2");
    expect(value(ctx, "B5")).toBe(30);
    calculateSheet(ctx, "id_1");
    expect(value(ctx, "B5")).toBe(40);
  });
});

test("a name on a hidden sheet does not show the sheet, another ends the group", () => {
  const ctx = makeContext();
  const target = { sheetId: "id_2", row: [0, 0], column: [0, 0] };
  ctx.luckysheetfile[1].hide = 1;
  expect(goToNameRange(ctx, target)).toBe(false);
  expect(ctx.currentSheetId).toBe("id_1");
  ctx.luckysheetfile[1].hide = 0;
  ctx.luckysheetfile.push({ ...ctx.luckysheetfile[0], id: "id_3", name: "C" });
  ctx.groupedSheetIds = ["id_1", "id_3"];
  goToNameRange(ctx, target);
  expect(ctx.currentSheetId).toBe("id_2");
  expect(ctx.groupedSheetIds).toBeUndefined();
});

test("a function goes behind the equals sign", () => {
  expect(insertFunctionName("=A1", 0, "IF")).toEqual({
    text: "=IF(A1",
    caret: 4,
  });
});

test("a read-only workbook gets no filter", () => {
  const ctx = makeContext();
  input(ctx, "A1", "x");
  input(ctx, "A2", "y");
  ctx.allowEdit = false;
  ctx.luckysheet_select_save = [{ row: [0, 0], column: [0, 0] }];
  createFilter(ctx);
  expect(ctx.luckysheet_filter_save).toBeUndefined();
  expect(ctx.luckysheet_select_save[0].row).toEqual([0, 0]);
});
