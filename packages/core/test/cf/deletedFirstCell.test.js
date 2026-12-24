import { makeContext } from "../formula/helpers";
import { addHighlightRule } from "../../src/modules/cfManage";
import { deleteRowCol } from "../../src/modules/rowcol";
import { deleteCells } from "../../src/modules/shiftCells";

/** A rule on A2:A6 (or the cells given) of an empty sheet. */
function sheet(formula, row = [1, 5], column = [0, 0]) {
  const ctx = makeContext();
  ctx.luckysheet_select_save = [{ row, column }];
  addHighlightRule(ctx, "formula", [formula], { cellColor: "#ff0000" });
  return ctx;
}

const ruleOf = (ctx) => {
  const [rule] = ctx.luckysheetfile[0].luckysheet_conditionformat_save;
  return [rule.conditionValue[0], rule.cellrange];
};

describe("a conditional format whose first cell is deleted", () => {
  const four = [{ row: [1, 4], column: [0, 0] }];

  test("rows", () => {
    const ctx = sheet("=A2>$C$1");
    deleteRowCol(ctx, { type: "row", start: 1, end: 1 });
    expect(ruleOf(ctx)).toEqual(["=A2>$C$1", four]);
  });

  test("rows, comparing with the one before", () => {
    [1, 2].forEach((row) => {
      const ctx = sheet("=A2<>A1");
      deleteRowCol(ctx, { type: "row", start: row, end: row });
      expect(ruleOf(ctx)).toEqual(["=A2<>A1", four]);
    });
  });

  test("columns", () => {
    const ctx = sheet("=B$1>1", [0, 0], [1, 5]);
    deleteRowCol(ctx, { type: "column", start: 0, end: 1 });
    expect(ruleOf(ctx)).toEqual(["=A$1>1", [{ row: [0, 0], column: [0, 3] }]]);
  });

  test("cells", () => {
    const ctx = sheet("=A2>1");
    deleteCells(ctx, { row: [1, 1], column: [0, 0] }, "up");
    expect(ruleOf(ctx)).toEqual(["=A2>1", four]);
  });

  test("what an absolute reference pointed at is gone", () => {
    const ctx = sheet("=A2>$C$2");
    deleteRowCol(ctx, { type: "row", start: 1, end: 1 });
    expect(ruleOf(ctx)).toEqual(["=A2>#REF!", four]);
  });
});
