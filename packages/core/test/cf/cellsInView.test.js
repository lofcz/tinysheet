import { makeHost, sheetOf } from "../editing/historyHarness";
import * as cfFormula from "../../src/modules/cfFormula";
import {
  addCFRule,
  getCFCells,
  getCFComputeMap,
} from "../../src/modules/ConditionFormat";
import { sortRange } from "../../src/modules/sort";
import { saveDefinedName } from "../../src/modules/names";

const formulaRule = (cellrange, formula) => ({
  type: "default",
  cellrange: [cellrange],
  format: { cellColor: "#ff0000" },
  conditionName: "formula",
  conditionRange: [],
  conditionValue: [formula],
});

function list(rows, cols = 3) {
  const host = makeHost({ rows, cols });
  host.act((d) => {
    const { data } = d.luckysheetfile[0];
    for (let r = 0; r < rows; r += 1) {
      const v = (r * 7) % 100;
      data[r][0] = { v, m: `${v}`, ct: { fa: "General", t: "n" } };
    }
  });
  return host;
}

afterEach(() => jest.restoreAllMocks());

describe.each([200, 9000])("a formula rule on %i rows", (rows) => {
  test("is evaluated for the cells asked for, once", () => {
    const host = list(rows);
    const all = { row: [0, rows - 1], column: [0, 0] };
    host.act((d) => {
      addCFRule(d, formulaRule(all, "=A1>50"));
    });
    const evaluate = jest.spyOn(cfFormula, "evaluateCFFormula");
    const view = Array.from({ length: 40 }, (_v, r) => ({ r, c: 0 }));
    const cells = getCFCells(host.ctx, view);
    expect(cells(8, 0)).toEqual({ cellColor: "#ff0000" });
    expect(cells(1, 0)).toBeNull();
    // painting again, also after a change of something else
    getCFCells({ ...host.ctx, scrollTop: 40 }, view);
    expect(evaluate).toHaveBeenCalledTimes(40);
    expect(cells(100, 0)).toBeNull();
    expect(cells(108, 0)).toEqual({ cellColor: "#ff0000" });
    // the same as the map of all cells
    const map = getCFComputeMap(host.ctx);
    expect(getCFComputeMap(host.ctx)).toBe(map);
    for (let r = 0; r < rows; r += 1) {
      expect(!!map[`${r}_0`]).toBe((r * 7) % 100 > 50);
    }
    expect(evaluate).toHaveBeenCalledTimes(rows);
  });

  test("follows a cell changed in the same update", () => {
    const host = list(rows);
    host.act((d) => {
      addCFRule(d, formulaRule({ row: [0, 9], column: [0, 0] }, "=A1>50"));
    });
    expect(getCFCells(host.ctx, [])(0, 0)).toBeNull();
    host.act((d) => {
      d.luckysheetfile[0].data[0][0].v = 99;
      expect(getCFCells(d, [])(0, 0)).toEqual({ cellColor: "#ff0000" });
      d.luckysheetfile[0].data[0][0].v = 1;
      expect(getCFCells(d, [])(0, 0)).toBeNull();
    });
  });
});

test("rules follow the names they use", () => {
  const host = list(20);
  host.act((d) => {
    saveDefinedName(d, { name: "Limit", refersTo: "=50" });
    addCFRule(d, formulaRule({ row: [0, 9], column: [0, 0] }, "=A1>Limit"));
  });
  const marked = () => Object.keys(getCFComputeMap(host.ctx));
  expect(marked()).toEqual(["8_0", "9_0"]);
  host.act((d) => {
    saveDefinedName(
      d,
      { name: "Limit", refersTo: "=60" },
      {
        name: "Limit",
        scope: null,
      }
    );
  });
  expect(marked()).toEqual(["9_0"]);
});

test("sorting by colour asks for the column it sorts by", () => {
  const host = list(100);
  const range = { row: [0, 99], column: [0, 2] };
  host.act((d) => {
    addCFRule(d, formulaRule(range, "=$A1>50"));
  });
  const evaluate = jest.spyOn(cfFormula, "evaluateCFFormula");
  host.act((d) => {
    sortRange(d, {
      range,
      levels: [{ index: 0, sortOn: "cellColor", color: "#ff0000" }],
    });
  });
  expect(evaluate.mock.calls.length).toBeLessThanOrEqual(100);
  const { data } = sheetOf(host.ctx);
  const flags = data.map(([cell]) => cell.v > 50);
  expect(flags.lastIndexOf(true)).toBe(flags.filter(Boolean).length - 1);
});
