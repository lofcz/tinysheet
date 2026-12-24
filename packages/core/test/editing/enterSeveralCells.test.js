import { handleGlobalEnter } from "../../src/events/keyboard";
import { replaceAllMatches } from "../../src/modules/searchReplace";
import { cellAt, makeHost, type, val } from "./historyHarness";

/** Enters `text` in every selected cell. */
function ctrlEnter(host, from, to, text) {
  host.select(from, to);
  host.act((ctx) => {
    const [{ row, column }] = ctx.luckysheet_select_save;
    ctx.luckysheetCellUpdate = [row[0], column[0]];
    const input = document.createElement("div");
    input.innerText = text;
    handleGlobalEnter(
      ctx,
      input,
      new KeyboardEvent("keydown", { key: "Enter", ctrlKey: true })
    );
  });
}

function replaceAll(host, from, to, options) {
  host.select("H1");
  host.act((ctx) => {
    replaceAllMatches(ctx, from, to, options);
  });
}

function host(cells) {
  const h = makeHost();
  Object.entries(cells).forEach(([a1, text]) => type(h, a1, text));
  return h;
}

const totals = { A1: "1", B1: "1", C1: "=A1*2", D1: "=B1+C1" };

test("formulas read all of the cells Ctrl+Enter fills", () => {
  const h = host(totals);
  ctrlEnter(h, "A1", "B1", "5");
  expect(val(h.ctx, "C1")).toBe(10);
  expect(val(h.ctx, "D1")).toBe(15);
});

test("formulas read all of the cells Replace All changes", () => {
  const h = host(totals);
  replaceAll(h, "1", "5", { matchEntire: true });
  expect(val(h.ctx, "C1")).toBe(10);
  expect(val(h.ctx, "D1")).toBe(15);
});

test("and those it empties", () => {
  const h = host({ A1: "1", A2: "3", B1: "=SUM(A1:A2)", C1: "=A1*2" });
  replaceAll(h, "1", "", { matchEntire: true });
  expect(val(h.ctx, "A1")).toBeUndefined();
  expect(val(h.ctx, "B1")).toBe(3);
  expect(val(h.ctx, "C1")).toBe(0);
});

test("an entry replaces formulas that read the cells before it", () => {
  const h = host({ A1: "1", B1: "=A1+1", C1: "=B1+1" });
  ctrlEnter(h, "A1", "C1", "7");
  ["A1", "B1", "C1"].forEach((a1) => {
    expect(val(h.ctx, a1)).toBe(7);
    expect(cellAt(h.ctx, a1).f).toBeUndefined();
  });
  h.undo();
  expect(cellAt(h.ctx, "C1")).toMatchObject({ f: "=B1+1", v: 3 });
});

test("formulas replaced by text stay replaced", () => {
  const h = host({ A1: "1", A2: "=A1+1", A3: "=A2+1" });
  replaceAll(h, "=", "#", { lookIn: "formulas" });
  expect(cellAt(h.ctx, "A2")).toMatchObject({ v: "#A1+1" });
  expect(cellAt(h.ctx, "A3")).toMatchObject({ v: "#A2+1" });
  expect(cellAt(h.ctx, "A3").f).toBeUndefined();
});
