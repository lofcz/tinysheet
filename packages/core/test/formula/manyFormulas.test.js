import { handleGlobalEnter } from "../../src/events/keyboard";
import { insertRowCol } from "../../src/modules/rowcol";
import { replaceAllMatches } from "../../src/modules/searchReplace";
import { deleteSelectedCellText } from "../../src/modules/selection";
import { sortSelection } from "../../src/modules/sort";
import { jfrefreshgrid } from "../../src/modules/refresh";
import {
  cellAt,
  makeHost,
  sheetOf,
  type,
  val,
} from "../editing/historyHarness";

const number = (v) => ({ v, m: String(v), ct: { fa: "General", t: "n" } });

/** Numbers in A, =A1*2 and so on in B, their total in C1. */
function columns(rows) {
  const host = makeHost({ rows: 1, cols: 8 });
  const sheet = sheetOf(host.ctx);
  sheet.data = Array.from({ length: rows }, (_v, r) => [
    number(1),
    { ...number(2), f: `=A${r + 1}*2` },
    r === 0 ? { ...number(2 * rows), f: "=SUM(B:B)" } : null,
    ...Array(5).fill(null),
  ]);
  sheet.calcChain = [
    { r: 0, c: 2, id: "id_1" },
    // (Excel lists them from the bottom)
    ...sheet.data.map((_row, r) => ({ r, c: 1, id: "id_1" })).reverse(),
  ];
  return host;
}

function countEvaluations(host, change) {
  const parse = jest.spyOn(host.ctx.formulaCache.parser, "parse");
  host.act(change);
  const { length } = parse.mock.calls;
  parse.mockRestore();
  return length;
}

test("Replace All calculates every formula once", () => {
  const host = columns(60);
  host.select("H1");
  const count = countEvaluations(host, (ctx) => {
    replaceAllMatches(ctx, "1", "5", { matchEntire: true });
  });
  expect(val(host.ctx, "C1")).toBe(600);
  expect(count).toBe(61);
});

test("so does Ctrl+Enter", () => {
  const host = columns(60);
  host.select("A1", "A60");
  const count = countEvaluations(host, (ctx) => {
    ctx.luckysheetCellUpdate = [0, 0];
    const input = document.createElement("div");
    input.innerText = "5";
    handleGlobalEnter(
      ctx,
      input,
      new KeyboardEvent("keydown", { key: "Enter", ctrlKey: true })
    );
  });
  expect(val(host.ctx, "C1")).toBe(600);
  expect(count).toBe(61);
});

test("a long column of formulas is cleared in linear time", () => {
  const host = columns(6000);
  host.select("B1", "B6000");
  const start = performance.now();
  host.act((ctx) => {
    deleteSelectedCellText(ctx);
    jfrefreshgrid(ctx, null, undefined);
  });
  expect(performance.now() - start).toBeLessThan(8000);
  expect(sheetOf(host.ctx).calcChain).toEqual([{ r: 0, c: 2, id: "id_1" }]);
  expect(val(host.ctx, "C1")).toBe(0);
  host.undo();
  expect(sheetOf(host.ctx).calcChain).toHaveLength(6001);
  type(host, "A6000", "3");
  expect(val(host.ctx, "B6000")).toBe(6);
  expect(val(host.ctx, "C1")).toBe(12004);
});

test("a formula that a sort moved goes on being calculated", () => {
  const host = makeHost();
  type(host, "A9", "3");
  type(host, "B1", "=$A$9");
  type(host, "B2", "2");
  type(host, "B3", "1");
  host.select("B1", "B3");
  host.act((ctx) => {
    sortSelection(ctx, true);
  });
  expect(cellAt(host.ctx, "B3").f).toBe("=$A$9");
  const insertRowColOp = {
    type: "row",
    index: 0,
    count: 1,
    direction: "lefttop",
    id: "id_1",
  };
  host.act((ctx) => insertRowCol(ctx, insertRowColOp), { insertRowColOp });
  type(host, "A10", "7");
  expect(val(host.ctx, "B4")).toBe(7);
});
