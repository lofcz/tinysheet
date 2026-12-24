import { makeContext, input, value } from "../formula/helpers";
import { updateCell } from "../../src/modules/cell";
import { valueShowEs } from "../../src/modules/format";
import { selectRangesOnSheet } from "../../src/modules/goTo";
import { goToNameRange } from "../../src/modules/names";

const editor = (text) => {
  const el = document.createElement("div");
  el.textContent = text;
  el.innerText = text;
  return el;
};

test("formulas read cells of several lines and formats", () => {
  const ctx = makeContext();
  input(ctx, "B1", "=LEN(A1)");
  input(ctx, "B2", "=COUNTA(A1:A3)");
  updateCell(ctx, 0, 0, editor("ab\ncd"));
  // Alt+Enter is one character in Excel: CODE gives 10
  input(ctx, "C1", '=A1="ab"&CHAR(10)&"cd"');
  expect(value(ctx, "B1")).toBe(5);
  expect(value(ctx, "B2")).toBe(1);
  expect(value(ctx, "C1")).toBe(true);
});

test("the editor shows all decimals of a percentage", () => {
  const shown = (v, m) =>
    valueShowEs(0, 0, [[{ v, m, ct: { fa: "0%", t: "n" } }]]);
  expect(shown(0.12345, "12%")).toBe("12.345%");
  expect(shown(0.12, "12%")).toBe("12%");
  expect(shown(0.12, "12.00%")).toBe("12.00%");
  expect(shown(0.07, "7%")).toBe("7%");
});

test("typing what a percentage shows enters it", () => {
  const ctx = makeContext();
  ctx.luckysheetfile[0].data[0][0] = {
    v: 0.12345,
    m: "12%",
    ct: { fa: "0%", t: "n" },
  };
  updateCell(ctx, 0, 0, editor("12%"));
  expect(value(ctx, "A1")).toBe(0.12);
});

test("locked cells that cannot be selected are not gone to", () => {
  const ctx = makeContext();
  const cells = { row: [0, 0], column: [0, 0] };
  ctx.luckysheetfile[1].config = {
    authority: { sheet: 1, selectLockedCells: 0, selectunLockedCells: 1 },
  };
  expect(selectRangesOnSheet(ctx, "id_2", [cells])).toBe(false);
  goToNameRange(ctx, { sheetId: "id_2", ...cells });
  expect(ctx.currentSheetId).toBe("id_1");
  ctx.luckysheetfile[1].data[0][0] = { v: 1, lo: 0 };
  expect(selectRangesOnSheet(ctx, "id_2", [cells])).toBe(true);
});
