import { makeContext, input, value, values } from "../formula/helpers";
import {
  createDataTable,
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
