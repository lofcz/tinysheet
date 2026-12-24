import { contextFactory } from "../factories/context";
import { clearRangeFormats } from "../../src/modules/clearFormat";
import {
  deleteRowCol,
  groupValuesRefresh,
  pasteClipboardContent,
  recalcAfterStructuralChange,
  updateCell,
} from "../../src";

const number = (v, more) => ({
  v,
  m: String(v),
  ct: { fa: "General", t: "n" },
  ...more,
});
const percent = { v: 9, m: "900.00%", ct: { fa: "0.00%", t: "n" } };

function book(formulaCell) {
  const row = () => [null, null, null];
  const ctx = contextFactory({
    luckysheetfile: [
      {
        name: "S",
        id: "id_1",
        order: 0,
        status: 1,
        data: [[{ ...percent }, formulaCell, null], row(), row(), row()],
        calcChain: formulaCell?.f ? [{ r: 0, c: 1, id: "id_1" }] : [],
      },
    ],
  });
  const cell = (c = 1) => ctx.luckysheetfile[0].data[0][c];
  return {
    ctx,
    shown: (c) => [cell(c)?.ct?.fa ?? "General", cell(c)?.v, cell(c)?.m],
    recalculate: () => {
      recalcAfterStructuralChange(ctx);
      groupValuesRefresh(ctx);
    },
  };
}

describe("the format a formula gives its cell", () => {
  it("is not taken when a row is deleted or the workbook recalculates", () => {
    const { ctx, shown, recalculate } = book(number(18, { f: "=A1*2" }));
    deleteRowCol(ctx, { type: "row", start: 2, end: 2, id: "id_1" });
    groupValuesRefresh(ctx);
    expect(shown()).toEqual(["General", 18, "18"]);
    ctx.luckysheetfile[0].data[0][0].v = 10;
    recalculate();
    expect(shown()).toEqual(["General", 20, "20"]);
  });

  it("nor by calculated cells of the host that name no format", () => {
    const { shown, recalculate } = book({ v: 18, m: "18", f: "=A1*2" });
    recalculate();
    expect(shown()).toEqual(["General", 18, "18"]);
  });

  it("stays away once the formats were cleared", () => {
    const { ctx, shown, recalculate } = book({
      v: 18,
      m: "1800.00%",
      f: "=A1*2",
      ct: { fa: "0.00%", t: "n" },
    });
    clearRangeFormats(ctx, { row: [0, 0], column: [1, 1] });
    recalculate();
    expect(shown()).toEqual(["General", 18, "18"]);
  });

  it.each([
    ["an empty cell", null],
    ["a number", number(5)],
    ["another formula", number(9, { f: "=A1" })],
  ])("is taken when the formula is entered into %s", (_name, cell) => {
    const typed = book(cell);
    updateCell(typed.ctx, 0, 1, null, "=A1*2");
    groupValuesRefresh(typed.ctx);
    typed.recalculate();
    expect(typed.shown()).toEqual(["0.00%", 18, "1800.00%"]);

    const pasted = book(cell);
    pasted.ctx.luckysheet_select_save = [{ row: [0, 0], column: [1, 1] }];
    pasteClipboardContent(pasted.ctx, "", "=A1*2");
    groupValuesRefresh(pasted.ctx);
    expect(pasted.shown()).toEqual(["0.00%", 18, "1800.00%"]);
  });

  it("is kept from the entry on, whatever the first result was", () => {
    const { ctx, shown, recalculate } = book(null);
    updateCell(ctx, 0, 1, null, "=A1/C1");
    groupValuesRefresh(ctx);
    ctx.luckysheetfile[0].data[0][2] = number(2);
    recalculate();
    expect(shown()).toEqual(["0.00%", 4.5, "450.00%"]);
  });
});
