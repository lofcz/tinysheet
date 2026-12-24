import { cell, input, makeContext, value } from "./helpers";
import {
  execFunctionGroup,
  groupValuesRefresh,
} from "../../src/modules/formula";
import { deleteSelectedCellText } from "../../src/modules/selection";
import { fillSelectionFromEdge } from "../../src/modules/dropCell";

// Excel: a formula has a value; that of a reference to a blank cell is 0
// (Microsoft, ISBLANK: only the blank cell itself is blank).
test.each([
  "=A1",
  "=Sheet1!A1",
  "=IF(TRUE,A1)",
  "=INDEX(A1:B2,1,1)",
  "=CHOOSE(1,A1)",
  "=LET(x,A1,x)",
  '=INDIRECT("A1")',
])("%s of a blank cell is 0", (formula) => {
  const ctx = makeContext();
  input(ctx, "D1", formula);
  expect(cell(ctx, "D1")).toMatchObject({ v: 0, m: "0", f: formula });
  expect(cell(ctx, "D1").ct.t).toBe("n");
});

test("what reads the formula sees a number", () => {
  const ctx = makeContext();
  input(ctx, "D1", "=A1");
  ["=ISBLANK(D1)", '=D1=""', "=COUNT(D1)", '=D1&""'].forEach((f, i) =>
    input(ctx, `F${i + 1}`, f)
  );
  expect([1, 2, 3, 4].map((r) => value(ctx, `F${r}`))).toEqual([
    false,
    false,
    1,
    "0",
  ]);
});

test("it is 0 after the cell is cleared, filled and recalculated", () => {
  const ctx = makeContext();
  input(ctx, "A1", "5");
  input(ctx, "D1", "=A1");
  expect(value(ctx, "D1")).toBe(5);
  const select = (row, column) => {
    ctx.luckysheet_select_save = [
      { row, column, row_focus: row[0], column_focus: column[0] },
    ];
  };
  select([0, 0], [0, 0]);
  deleteSelectedCellText(ctx);
  execFunctionGroup(ctx, 0, 0, "");
  groupValuesRefresh(ctx);
  expect(value(ctx, "D1")).toBe(0);
  select([0, 2], [3, 3]);
  fillSelectionFromEdge(ctx, "down");
  groupValuesRefresh(ctx);
  expect(value(ctx, "D3")).toBe(0);
  delete cell(ctx, "D3").v;
  execFunctionGroup(ctx, null, null, null, "id_1", undefined, true);
  groupValuesRefresh(ctx);
  expect(value(ctx, "D3")).toBe(0);
});

test("an empty text stays an empty text", () => {
  const ctx = makeContext();
  input(ctx, "D1", '=""');
  input(ctx, "E1", '=IF(A1="","",A1)');
  expect(value(ctx, "D1")).toBe("");
  expect(value(ctx, "E1")).toBe("");
});
