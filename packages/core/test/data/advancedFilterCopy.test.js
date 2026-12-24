import { makeContext, input, values } from "../formula/helpers";
import {
  advancedFilter,
  clearAdvancedFilter,
  runAdvancedFilterCommand,
} from "../../src/modules/advancedFilter";

/** Name / Sales of three records from row `top` (1-based) of columns A:B. */
function setup(top) {
  const ctx = makeContext({ rows: 30, cols: 6 });
  [
    ["Name", "Sales"],
    ["x", "1"],
    ["y", "2"],
    ["z", "3"],
  ].forEach((row, i) =>
    row.forEach((v, c) => input(ctx, `${"AB"[c]}${top + i}`, v))
  );
  return ctx;
}
const listAt = (top) => ({ row: [top - 1, top + 2], column: [0, 1] });
const protect = (ctx) => {
  const config = { authority: { sheet: 1, filter: 1 } };
  ctx.luckysheetfile[0].config = config;
  ctx.config = config;
};

describe("Advanced Filter: copy to another location", () => {
  test("a list below the destination is copied and kept", () => {
    const ctx = setup(10);
    const res = advancedFilter(ctx, {
      list: listAt(10),
      action: "copy",
      copyTo: { row: [0, 0], column: [0, 0] },
    });
    expect(res).toEqual({ matched: 3, total: 3 });
    const table = [
      ["Name", "Sales"],
      ["x", 1],
      ["y", 2],
      ["z", 3],
    ];
    expect(values(ctx, "A1", "B4")).toEqual(table);
    expect(values(ctx, "A10", "B13")).toEqual(table);
  });

  test("criteria below the destination are kept", () => {
    const ctx = setup(1);
    input(ctx, "D20", "Name");
    input(ctx, "D21", "y");
    advancedFilter(ctx, {
      list: listAt(1),
      criteria: { row: [19, 20], column: [3, 3] },
      action: "copy",
      copyTo: { row: [0, 0], column: [3, 3] },
    });
    expect(values(ctx, "D1", "E2")).toEqual([
      ["Name", "Sales"],
      ["y", 2],
    ]);
    expect(values(ctx, "D20", "D21")).toEqual([["Name"], ["y"]]);
  });

  test("an extract that would run into the list is refused", () => {
    const ctx = setup(4);
    const res = advancedFilter(ctx, {
      list: listAt(4),
      action: "copy",
      copyTo: { row: [1, 1], column: [0, 0] },
    });
    expect(res.error).toBe("copyOverlapsList");
    expect(values(ctx, "A4", "B5")).toEqual([
      ["Name", "Sales"],
      ["x", 1],
    ]);
    expect(values(ctx, "A2", "A2")).toEqual([[undefined]]);
  });

  test("an old extract below the new one is cleared", () => {
    const ctx = setup(1);
    input(ctx, "D9", "old");
    advancedFilter(ctx, {
      list: listAt(1),
      action: "copy",
      copyTo: { row: [0, 0], column: [3, 3] },
    });
    expect(values(ctx, "D9", "D9")).toEqual([[undefined]]);
  });
});

describe("Advanced Filter on a protected sheet", () => {
  test("neither hides rows nor writes, and says why", () => {
    const ctx = setup(1);
    protect(ctx);
    const inPlace = { list: { row: [0, 3], column: [0, 0] }, unique: true };
    expect(advancedFilter(ctx, inPlace).error).toBe("readOnly");
    expect(ctx.config.rowhidden).toBeUndefined();
    expect(ctx.protectionAlert).toBeTruthy();
    runAdvancedFilterCommand(ctx, {
      ...inPlace,
      action: "copy",
      copyTo: { row: [0, 0], column: [3, 3] },
    });
    expect(values(ctx, "D1", "D1")).toEqual([[undefined]]);
    // the message of the protection is the only one
    expect(ctx.cellToolsNotice).toBeUndefined();
  });

  test("Clear leaves the hidden rows", () => {
    const ctx = setup(1);
    input(ctx, "D1", "Name");
    input(ctx, "D2", "x");
    advancedFilter(ctx, {
      list: listAt(1),
      criteria: { row: [0, 1], column: [3, 3] },
    });
    ctx.config.authority = { sheet: 1 };
    expect(clearAdvancedFilter(ctx)).toBe(false);
    expect(Object.keys(ctx.config.rowhidden)).toEqual(["2", "3"]);
  });
});
