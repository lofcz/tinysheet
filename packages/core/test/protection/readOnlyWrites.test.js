import { produce } from "immer";
import { makeContext, input, cell, value } from "../formula/helpers";
import { select } from "../clipboard/helpers";
import { sortSelection, sortRange } from "../../src/modules/sort";
import { applyTextToColumns } from "../../src/modules/splitColumn";
import { insertSparklines } from "../../src/modules/sparkline";
import { advancedFilter } from "../../src/modules/advancedFilter";
import { flashFill } from "../../src/modules/flashFill";
import {
  createTable,
  getTables,
  resizeTable,
  setTableOptions,
} from "../../src/modules/tables";
import {
  clearGroupedSheetsContents,
  mirrorGroupedSheetEdits,
} from "../../src/modules/sheet";
import { applySubtotals } from "../../src/modules/subtotal";
import { convertToNumber } from "../../src/modules/errorChecking";
import {
  clearDataVerificationDialog,
  confirmDataVerification,
} from "../../src/modules/dataVerification";

function sheet(config = {}) {
  const ctx = makeContext();
  ctx.luckysheetCellUpdate = [];
  ctx.config = config;
  ctx.luckysheetfile[0].config = config;
  return ctx;
}
const column = (ctx, name, rows) =>
  rows.map((r) => value(ctx, `${name}${r}`) ?? null);

describe.each([
  ["row", { rowReadOnly: { 1: 1 } }],
  ["column", { colReadOnly: { 0: 1 } }],
  ["cell", { cellReadOnly: { "1_0": 1 } }],
])("a read-only %s", (_name, config) => {
  test("is not sorted, and the user is told", () => {
    const ctx = sheet(config);
    [1, 2, 3].forEach((v, i) => input(ctx, `A${i + 1}`, `${v}`));
    select(ctx, "A1", "A3");
    sortSelection(ctx, false);
    expect(column(ctx, "A", [1, 2, 3])).toEqual(["1", "2", "3"].map(Number));
    expect(ctx.warnDialog).toBeTruthy();
    // elsewhere sorting goes on
    [1, 2].forEach((v, i) => input(ctx, `C${i + 5}`, `${v}`));
    sortRange(ctx, {
      range: { row: [4, 5], column: [2, 2] },
      levels: [{ index: 2, order: "desc" }],
    });
    expect(column(ctx, "C", [5, 6])).toEqual([2, 1]);
  });

  test("takes no split text", () => {
    const ctx = sheet(config);
    ctx.luckysheetfile[0].data[0][2] = { v: "a,b", m: "a,b" };
    ctx.luckysheetfile[0].data[1][2] = { v: "c,d", m: "c,d" };
    const split = (destination) =>
      applyTextToColumns(
        ctx,
        { row: [0, 1], column: [2, 2] },
        { mode: "delimited", delimiters: { comma: true }, destination }
      );
    split({ r: 0, c: 0 });
    expect(column(ctx, "A", [1, 2])).toEqual([null, null]);
    expect(ctx.warnDialog).toBeTruthy();
    split({ r: 4, c: 4 });
    expect(column(ctx, "E", [5, 6])).toEqual(["a", "c"]);
  });

  test("takes no sparkline", () => {
    const ctx = sheet(config);
    expect(
      insertSparklines(ctx, { type: "line", data: "D1:F1", location: "A2" })
    ).toEqual({ error: "location" });
    expect(ctx.luckysheetfile[0].sparklineGroups).toBeUndefined();
    expect(
      insertSparklines(ctx, { type: "line", data: "D1:F1", location: "C5" })
        .group
    ).toBeDefined();
  });

  test("takes no copy of a filtered list", () => {
    const ctx = sheet(config);
    ["h", "a", "b"].forEach((v, i) => input(ctx, `D${i + 1}`, v));
    const res = advancedFilter(ctx, {
      list: { row: [0, 2], column: [3, 3] },
      criteria: null,
      action: "copy",
      copyTo: { row: [0, 0], column: [0, 0] },
      unique: false,
    });
    expect(res.error).toBe("readOnly");
    expect(column(ctx, "A", [1, 2, 3])).toEqual([null, null, null]);
  });

  test("is not filled by Flash Fill", () => {
    const ctx = sheet(config);
    ["Ann Lee", "Bob Ray", "Cid Fox"].forEach((v, i) =>
      input(ctx, `B${i + 1}`, v)
    );
    input(ctx, "A1", "Ann");
    select(ctx, "A1");
    flashFill(ctx);
    expect(column(ctx, "A", [1, 2, 3])).toEqual(["Ann", null, null]);
  });
});

describe("a table and its read-only cells", () => {
  const span = (r1, r2, c1, c2) => ({ row: [r1, r2], column: [c1, c2] });
  const withTable = (config) => {
    const ctx = sheet(config);
    ["g", "a", "b", "c"].forEach((v, i) => input(ctx, `B${i + 1}`, v));
    ["n", "1", "2", "3"].forEach((v, i) => input(ctx, `C${i + 1}`, v));
    return ctx;
  };
  const locked = { cellReadOnly: { "4_2": 1 } };
  const table = (ctx) => getTables(ctx, "id_1")[0]?.table;

  test("none is made of them", () => {
    const ctx = withTable({ rowReadOnly: { 0: 1 } });
    expect(createTable(ctx, "id_1", span(0, 3, 1, 2))).toEqual({});
    expect(table(ctx)).toBeUndefined();
    expect(ctx.warnDialog).toBeTruthy();
  });

  test("it does not grow over them, its total row neither", () => {
    const ctx = withTable(locked);
    createTable(ctx, "id_1", span(0, 3, 1, 2));
    expect(resizeTable(ctx, table(ctx).name, span(0, 4, 1, 2))).toBe(
      "protected"
    );
    expect(setTableOptions(ctx, table(ctx).name, { totalRow: true })).toBe(
      "protected"
    );
    expect(table(ctx).range).toEqual(span(0, 3, 1, 2));
    expect(cell(ctx, "C5")).toBeFalsy();
    expect(resizeTable(ctx, table(ctx).name, span(0, 3, 1, 3))).toBeNull();
  });

  test("a formula typed in a column is not copied to them", () => {
    const ctx = withTable({ cellReadOnly: { "2_3": 1 } });
    createTable(ctx, "id_1", span(0, 3, 1, 2));
    input(ctx, "D2", "=C2*2");
    expect(value(ctx, "D2")).toBe(2);
    expect(cell(ctx, "D3")).toBeFalsy();
    expect(ctx.warnDialog).toBeFalsy();
  });
});

test("subtotals leave a list with read-only rows", () => {
  const ctx = sheet({ rowReadOnly: { 2: 1 } });
  ["g", "a", "a", "b"].forEach((v, i) => input(ctx, `B${i + 1}`, v));
  ["n", "1", "2", "3"].forEach((v, i) => input(ctx, `C${i + 1}`, v));
  const res = applySubtotals(ctx, {
    range: { row: [0, 3], column: [1, 2] },
    groupBy: 1,
    func: "SUM",
    columns: [2],
    replace: true,
    summaryBelow: true,
  });
  expect(res.ok).toBe(false);
  expect(column(ctx, "B", [1, 2, 3, 4, 5])).toEqual(["g", "a", "a", "b", null]);
  expect(ctx.warnDialog).toBeTruthy();
});

test("a number stored as text in a read-only cell stays text", () => {
  const ctx = sheet({ cellReadOnly: { "0_0": 1 } });
  ctx.luckysheetfile[0].data[0][0] = { v: "5", m: "5", ct: { t: "s" } };
  expect(convertToNumber(ctx, 0, 0)).toBe(false);
  expect(value(ctx, "A1")).toBe("5");
});

test("the validation of read-only cells is not changed", () => {
  const ctx = sheet({ cellReadOnly: { "0_0": 1 } });
  ctx.luckysheetfile[0].dataVerification = { "0_0": { type: "any" } };
  const dialog = (rangeTxt) => {
    ctx.dataVerification = {
      dataRegulation: {
        type: "checkbox",
        value1: "yes",
        value2: "no",
        rangeTxt,
      },
    };
  };
  const rules = () => Object.keys(ctx.luckysheetfile[0].dataVerification);
  dialog("A1:B1");
  expect(confirmDataVerification(ctx, {}, {})).toBe(false);
  clearDataVerificationDialog(ctx);
  expect(rules()).toEqual(["0_0"]);
  expect(cell(ctx, "B1")).toBeFalsy();
  dialog("B1");
  expect(confirmDataVerification(ctx, {}, {})).toBe(true);
  expect(rules()).toEqual(["0_0", "0_1"]);
});

test.each([
  ["read-only", { cellReadOnly: { "0_0": 1 } }],
  ["locked", { authority: { sheet: 1 } }],
])("%s cells of a grouped sheet are left alone", (name, config) => {
  const base = sheet();
  const [, other] = base.luckysheetfile;
  other.config = config;
  other.data[0][0] = { v: "kept" };
  other.data[0][1] = { v: "old", lo: 0 };
  base.groupedSheetIds = ["id_1", "id_2"];
  const typed = produce(base, (draft) => {
    draft.luckysheetfile[0].data[0][0] = { v: "x" };
    draft.luckysheetfile[0].data[0][1] = { v: "y" };
    mirrorGroupedSheetEdits(base, draft);
  });
  expect(value(typed, "A1", "id_2")).toBe("kept");
  expect(value(typed, "B1", "id_2")).toBe("y");
  const cleared = produce(typed, (draft) => {
    select(draft, "A1", "B1");
    clearGroupedSheetsContents(draft);
  });
  expect(value(cleared, "A1", "id_2")).toBe("kept");
  // typing on the other sheet left the cell unlocked
  expect(value(cleared, "B1", "id_2") ?? null).toBeNull();
});

test("Flash Fill leaves the locked cells of a protected sheet", () => {
  const ctx = sheet({ authority: { sheet: 1 } });
  ["Ann Lee", "Bob Ray"].forEach((v, i) => {
    ctx.luckysheetfile[0].data[i][1] = { v, m: v };
  });
  ctx.luckysheetfile[0].data[0][0] = { v: "Ann", m: "Ann" };
  select(ctx, "A1");
  flashFill(ctx);
  expect(cell(ctx, "A2")).toBeFalsy();
});
