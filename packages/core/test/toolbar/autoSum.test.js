import { makeContext, input, value, cell } from "../formula/helpers";
import { select } from "../clipboard/helpers";
import { autoSelectionFormula } from "../../src/modules/toolbar";
import { updateCell } from "../../src/modules/cell";
import { groupValuesRefresh } from "../../src/modules/formula";

const fill = (ctx, cells) =>
  Object.entries(cells).forEach(([a1, text]) => input(ctx, a1, text));

/** AutoSum on the selected ranges; returns the editor. */
function autoSum(ctx, ...ranges) {
  ctx.luckysheetCellUpdate = [];
  ctx.luckysheet_select_save = ranges.map(([from, to]) => {
    select(ctx, from, to);
    return ctx.luckysheet_select_save[0];
  });
  const editor = document.createElement("div");
  autoSelectionFormula(ctx, editor, null, "SUM", {});
  groupValuesRefresh(ctx);
  return editor;
}

const formulas = (ctx) =>
  Object.fromEntries(
    ctx.luckysheetfile[0].data.flatMap((row, r) =>
      row.flatMap((c, i) =>
        c?.f ? [[`${String.fromCharCode(65 + i)}${r + 1}`, c.f]] : []
      )
    )
  );

describe("AutoSum", () => {
  test("a blank last cell of the selection takes the total", () => {
    const ctx = makeContext();
    fill(ctx, { A1: "1", A2: "2", A3: "3" });
    autoSum(ctx, ["A1", "A4"]);
    expect(formulas(ctx)).toEqual({ A4: "=SUM(A1:A3)" });
    expect(value(ctx, "A4")).toBe(6);
  });

  test("without room in the selection the next free cell takes it", () => {
    const ctx = makeContext();
    fill(ctx, { A1: "1", A2: "2", A3: "text", B1: "3", C1: "4" });
    autoSum(ctx, ["A1", "A2"]);
    expect(formulas(ctx)).toEqual({ A4: "=SUM(A1:A2)" });
    autoSum(ctx, ["B1", "C1"]);
    expect(formulas(ctx).D1).toBe("=SUM(B1:C1)");
  });

  test("a blank last row and column take the totals and the grand total", () => {
    const ctx = makeContext();
    fill(ctx, { A1: "1", B1: "3", A2: "2", B2: "4" });
    autoSum(ctx, ["A1", "C3"]);
    expect(formulas(ctx)).toEqual({
      C1: "=SUM(A1:B1)",
      C2: "=SUM(A2:B2)",
      A3: "=SUM(A1:A2)",
      B3: "=SUM(B1:B2)",
      C3: "=SUM(C1:C2)",
    });
    expect(value(ctx, "C3")).toBe(10);
  });

  test("an entire column is summed below its last value", () => {
    const ctx = makeContext();
    fill(ctx, { A1: "1", A2: "2" });
    autoSum(ctx, ["A1", "A12"]);
    expect(formulas(ctx)).toEqual({ A3: "=SUM(A1:A2)" });
  });

  test("the proposal ends at a blank among the numbers", () => {
    const ctx = makeContext();
    fill(ctx, { A1: "10", A3: "5", A4: "6" });
    expect(autoSum(ctx, ["A5"]).textContent).toBe("=SUM(A3:A4)");
    expect(autoSum(ctx, ["A7"]).textContent).toBe("=SUM(A3:A6)");
  });

  test("a selected merged area is one cell", () => {
    const ctx = makeContext();
    fill(ctx, { A1: "1", A2: "2" });
    const mc = { r: 2, c: 0, rs: 1, cs: 2 };
    ctx.config.merge = { "2_0": mc };
    ctx.luckysheetfile[0].data[2][0] = { mc };
    ctx.luckysheetfile[0].data[2][1] = { mc: { r: 2, c: 0 } };
    expect(autoSum(ctx, ["A3", "B3"]).textContent).toBe("=SUM(A1:A2)");
    expect(formulas(ctx)).toEqual({});
  });

  test("cells selected one by one each get a total", () => {
    const ctx = makeContext();
    fill(ctx, { A1: "1", A2: "2", C1: "3", C2: "4" });
    autoSum(ctx, ["A3"], ["C3"]);
    expect(formulas(ctx)).toEqual({ A3: "=SUM(A1:A2)", C3: "=SUM(C1:C2)" });
  });

  test("formulas reading the total follow, whatever else is selected", () => {
    const ctx = makeContext();
    fill(ctx, { A1: "1", A2: "2", D1: "x", D2: "y", B1: "=A3*2" });
    autoSum(ctx, ["A1", "A2"], ["D1", "D2"]);
    expect(value(ctx, "A3")).toBe(3);
    expect(value(ctx, "B1")).toBe(6);
  });

  test("formulas follow the entry after AutoSum, entered or not", () => {
    const ctx = makeContext();
    fill(ctx, { A1: "1", A2: "2", B1: "=A3*2", C1: "=A1*2" });
    const editor = autoSum(ctx, ["A3"]);
    editor.innerText = editor.textContent;
    updateCell(ctx, 2, 0, editor);
    groupValuesRefresh(ctx);
    expect(value(ctx, "B1")).toBe(6);
    autoSum(ctx, ["A5"]);
    input(ctx, "A1", "50");
    expect(value(ctx, "C1")).toBe(100);
  });

  test("locked and read-only cells get no total", () => {
    const locked = makeContext();
    fill(locked, { A1: "1", A2: "2" });
    ["A1", "A2"].forEach((a1) => (cell(locked, a1).lo = 0));
    locked.config.authority = { sheet: 1 };
    autoSum(locked, ["A1", "A2"]);
    expect(formulas(locked)).toEqual({});
    expect(locked.protectionAlert).toBeTruthy();

    const readOnly = makeContext();
    fill(readOnly, { A1: "1", A2: "2" });
    readOnly.config.rowReadOnly = { 2: 1 };
    autoSum(readOnly, ["A1", "A2"]);
    expect(formulas(readOnly)).toEqual({});
  });
});
