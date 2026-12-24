import { makeContext, input, value, values } from "../formula/helpers";
import {
  canGoalSeek,
  createDataTable,
  goalSeek,
} from "../../src/modules/whatIf";
import { advancedFilter } from "../../src/modules/advancedFilter";
import { handleFreeze } from "../../src/modules/toolbar";

const configure = (ctx, config) => {
  ctx.config = config;
  ctx.luckysheetfile[0].config = config;
};

const READ_ONLY = [
  ["a column", { colReadOnly: { 3: 1 } }],
  ["a cell", { cellReadOnly: { "1_3": 1 } }],
];

describe.each(READ_ONLY)("%s that is read-only", (_name, config) => {
  test("is not changed by Goal Seek", () => {
    const ctx = makeContext();
    input(ctx, "D2", "5");
    input(ctx, "A1", "=D2*2");
    configure(ctx, config);
    const changingCell = { r: 1, c: 3 };
    expect(canGoalSeek(ctx, changingCell)).toBe(false);
    const setCell = { r: 0, c: 0 };
    expect(goalSeek(ctx, { setCell, toValue: 40, changingCell }).error).toBe(
      "notAllowed"
    );
    expect(value(ctx, "D2")).toBe(5);
  });

  test("takes no data table", () => {
    const ctx = makeContext();
    input(ctx, "A1", "5");
    input(ctx, "D1", "=A1*2");
    input(ctx, "C2", "1");
    input(ctx, "D2", "keep");
    configure(ctx, config);
    const range = { row: [0, 1], column: [2, 3] };
    expect(createDataTable(ctx, { range, colInput: { r: 0, c: 0 } })).toBe(
      "notAllowed"
    );
    expect(value(ctx, "D2")).toBe("keep");
  });

  test("takes no extract of Advanced Filter", () => {
    const ctx = makeContext();
    ["h", "a", "b"].forEach((v, i) => input(ctx, `A${i + 1}`, v));
    input(ctx, "D2", "keep");
    configure(ctx, config);
    const res = advancedFilter(ctx, {
      list: { row: [0, 2], column: [0, 0] },
      action: "copy",
      copyTo: { row: [0, 0], column: [3, 3] },
    });
    expect(res.error).toBe("readOnly");
    expect(values(ctx, "D1", "D2")).toEqual([[undefined], ["keep"]]);
  });
});

describe.each([
  ["protected sheet", { authority: { sheet: 1 } }],
  ["read-only row", { rowReadOnly: { 2: 1 } }],
])("panes on a %s", (_name, config) => {
  const setup = () => {
    const ctx = makeContext();
    ctx.visibledatarow = Array.from({ length: 12 }, (_, i) => (i + 1) * 20);
    ctx.visibledatacolumn = Array.from({ length: 8 }, (_, i) => (i + 1) * 74);
    ctx.cellmainHeight = 400;
    ctx.cellmainWidth = 600;
    configure(ctx, config);
    ctx.luckysheet_select_save = [
      { row: [2, 2], column: [1, 1], row_focus: 2, column_focus: 1 },
    ];
    return ctx;
  };
  const frozen = (ctx) => ctx.luckysheetfile[0].frozen;

  test("are frozen and unfrozen", () => {
    const ctx = setup();
    expect(handleFreeze(ctx, "freeze-panes")).toBe("ok");
    expect(frozen(ctx).range).toEqual({ row_focus: 1, column_focus: 0 });
    expect(handleFreeze(ctx, "unfreeze")).toBe("ok");
    expect(frozen(ctx)).toBeUndefined();
    expect(handleFreeze(ctx, "freeze-top-row")).toBe("ok");
  });

  test("are split, but not in view mode", () => {
    const ctx = setup();
    expect(handleFreeze(ctx, "split")).toBe("ok");
    expect(frozen(ctx).split).toBe(true);
    const view = setup();
    view.allowEdit = false;
    expect(handleFreeze(view, "freeze-panes")).toBeUndefined();
  });
});
