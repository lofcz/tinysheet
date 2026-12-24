import { makeContext, input, value, values } from "../formula/helpers";
import {
  createDataTable,
  finishGoalSeek,
  goalSeek,
  recalcDataTables,
  runGoalSeekCommand,
  validateDataTable,
} from "../../src/modules/whatIf";

const protect = (ctx) => {
  const config = { authority: { sheet: 1 } };
  ctx.luckysheetfile[0].config = config;
  ctx.config = config;
};
const table = { row: [2, 4], column: [0, 1] };

function tableSheet() {
  const ctx = makeContext();
  input(ctx, "B1", "2");
  input(ctx, "B3", "=B1*10");
  input(ctx, "A4", "1");
  input(ctx, "A5", "3");
  return ctx;
}

describe("input cells outside the sheet", () => {
  test("Goal Seek reports them", () => {
    const ctx = makeContext();
    input(ctx, "A1", "=B1*2");
    const setCell = { r: 0, c: 0 };
    [
      { r: 4999, c: 1 },
      { r: 0, c: 500 },
    ].forEach((changingCell) =>
      expect(goalSeek(ctx, { setCell, toValue: 4, changingCell }).error).toBe(
        "notNumeric"
      )
    );
  });

  test("data tables refuse them, imported ones keep their values", () => {
    const ctx = tableSheet();
    const colInput = { r: 4999, c: 1 };
    expect(validateDataTable(ctx, { range: table, colInput })).toBe("noInput");
    input(ctx, "B4", "7");
    ctx.luckysheetfile[0].dataTables = [
      { id: "a", range: table, colInput },
      {
        id: "b",
        range: { row: [2, 9000], column: [0, 300] },
        colInput: { r: 0, c: 1 },
      },
      {
        id: "c",
        range: { row: [9000, 9001], column: [0, 1] },
        colInput: { r: 0, c: 1 },
      },
    ];
    expect(() => recalcDataTables(ctx)).not.toThrow();
    // (table "b" covers the same cells and can be computed)
    expect(values(ctx, "B4", "B5")).toEqual([[10], [30]]);
    expect(value(ctx, "B1")).toBe(2);
  });
});

describe("values that are only tried", () => {
  const size = (ctx) => {
    const { data } = ctx.luckysheetfile[0];
    return [data.length, data[0].length];
  };

  test("Goal Seek does not grow the sheet for an array", () => {
    const ctx = makeContext();
    const before = size(ctx);
    input(ctx, "A1", "2");
    input(ctx, "C1", "=SEQUENCE(A1)");
    input(ctx, "D1", "=C1*0+SQRT(A1)");
    const changingCell = { r: 0, c: 0 };
    runGoalSeekCommand(ctx, {
      setCell: { r: 0, c: 3 },
      toValue: 100,
      changingCell,
    });
    expect(size(ctx)).toEqual(before);
    finishGoalSeek(ctx, "restore");
    expect(size(ctx)).toEqual(before);
    expect(values(ctx, "C1", "C3")).toEqual([[1], [2], [undefined]]);
  });

  test("nor does a data table", () => {
    const ctx = makeContext();
    const before = size(ctx);
    input(ctx, "B1", "2");
    input(ctx, "B3", "=ROWS(C1#)");
    input(ctx, "C1", "=SEQUENCE(B1)");
    input(ctx, "A4", "3");
    input(ctx, "A5", "500");
    createDataTable(ctx, { range: table, colInput: { r: 0, c: 1 } });
    expect(size(ctx)).toEqual(before);
    expect(value(ctx, "B4")).toBe(3);
    expect(values(ctx, "C1", "C3")).toEqual([[1], [2], [undefined]]);
  });
});

describe("protected and read-only sheets", () => {
  test("Goal Seek leaves a locked changing cell alone", () => {
    const ctx = makeContext();
    input(ctx, "A1", "=B1*2");
    input(ctx, "B1", "1");
    protect(ctx);
    const options = {
      setCell: { r: 0, c: 0 },
      toValue: 4,
      changingCell: { r: 0, c: 1 },
    };
    runGoalSeekCommand(ctx, options);
    expect(value(ctx, "B1")).toBe(1);
    expect(ctx.protectionAlert).toBeTruthy();
    expect(ctx.goalSeekStatus).toBeUndefined();
    ctx.luckysheetfile[0].data[0][1].lo = 0;
    runGoalSeekCommand(ctx, options);
    expect(value(ctx, "B1")).toBeCloseTo(2);
    ctx.config = {};
    ctx.luckysheetfile[0].config = {};
    ctx.allowEdit = false;
    runGoalSeekCommand(ctx, { ...options, toValue: 10 });
    expect(value(ctx, "B1")).toBeCloseTo(2);
  });

  test("nor over merged cells", () => {
    const options = { range: table, colInput: { r: 0, c: 1 } };
    const merge = (r, c, rs, cs) => {
      const ctx = tableSheet();
      ctx.config = { merge: { [`${r}_${c}`]: { r, c, rs, cs } } };
      ctx.luckysheetfile[0].config = ctx.config;
      return ctx;
    };
    const ctx = merge(4, 1, 2, 1);
    expect(createDataTable(ctx, options)).toBe("notAllowed");
    expect(ctx.warnDialog).toBeTruthy();
    expect(ctx.luckysheetfile[0].dataTables).toBeUndefined();
    expect(createDataTable(merge(3, 2, 2, 1), options)).toBeNull();
  });

  test("a data table is not written over locked cells", () => {
    const options = { range: table, colInput: { r: 0, c: 1 } };
    let ctx = tableSheet();
    protect(ctx);
    expect(createDataTable(ctx, options)).toBe("notAllowed");
    expect(ctx.protectionAlert).toBeTruthy();
    expect(value(ctx, "B4")).toBeUndefined();
    ctx = tableSheet();
    ctx.allowEdit = false;
    expect(createDataTable(ctx, options)).toBe("notAllowed");
    expect(ctx.luckysheetfile[0].dataTables).toBeUndefined();
  });
});
