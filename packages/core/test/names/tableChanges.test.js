import { cell, input, makeContext, value, values } from "../formula/helpers";
import {
  checkTableResize,
  createTable,
  fillCalculatedColumn,
  findTable,
  resizeTable,
  setTableOptions,
  setTableTotalFunction,
} from "../../src/modules/tables";
import {
  addTableSlicers,
  clearSlicerFilter,
  selectSlicerItem,
  setTableColumnFilter,
  setTableFilterButton,
  removeSlicer,
} from "../../src/modules/tableFilter";
import { createPivotTable } from "../../src/modules/pivot";
import {
  convertToNumber,
  copyFormulaFromSource,
  lockCell,
} from "../../src/modules/errorChecking";

/** A1:B4 = Item / Qty, optionally with a total row in row 5. */
function setup(totalRow = false) {
  const ctx = makeContext();
  [
    ["Item", "Qty"],
    ["Pen", "2"],
    ["Book", "1"],
    ["Cup", "4"],
  ].forEach((row, r) =>
    row.forEach((v, c) => input(ctx, `${"AB"[c]}${r + 1}`, v))
  );
  createTable(ctx, "id_1", { row: [0, 3], column: [0, 1] });
  if (totalRow) setTableOptions(ctx, "Table1", { totalRow: true });
  return ctx;
}

const range = (r2, c2 = 1, c1 = 0) => ({ row: [0, r2], column: [c1, c2] });

function protect(ctx) {
  ctx.config.authority = { sheet: 1 };
  ctx.luckysheetfile[0].config = ctx.config;
}

describe("resizing a table", () => {
  test("the total row stays the last one", () => {
    const ctx = setup(true);
    expect(value(ctx, "B5")).toBe(7);
    input(ctx, "A6", "Bag");
    expect(resizeTable(ctx, "Table1", range(6))).toBeNull();
    expect(values(ctx, "A5", "B7")).toEqual([
      [undefined, undefined],
      ["Bag", undefined],
      ["Total", 7],
    ]);
    input(ctx, "B6", "3");
    expect(value(ctx, "B7")).toBe(10);
    expect(cell(ctx, "B6").bl).toBeUndefined();
  });
  test("the total row does not overwrite cells", () => {
    const ctx = setup(true);
    input(ctx, "B8", "x");
    expect(checkTableResize(ctx, "Table1", range(7))).toBe("noRoom");
    expect(resizeTable(ctx, "Table1", range(2))).toBe("noRoom");
    expect(value(ctx, "B3")).toBe(1);
    expect(value(ctx, "B8")).toBe("x");
    expect(findTable(ctx, "Table1").table.range).toEqual(range(4));
  });
  test("the new range overlaps the table's, and no PivotTable", () => {
    const ctx = setup();
    expect(checkTableResize(ctx, "Table1", range(3, 5, 4))).toBe(
      "invalidRange"
    );
    const { error } = createPivotTable(
      ctx,
      { table: "Table1" },
      { newSheet: false, sheetId: "id_1", anchor: { r: 3, c: 3 } }
    );
    expect(error).toBeUndefined();
    expect(resizeTable(ctx, "Table1", range(5, 4))).toBe("overlap");
    expect(
      createTable(ctx, "id_1", { row: [2, 4], column: [4, 6] }).error
    ).toBe("overlap");
  });
});

describe("a protected sheet", () => {
  test("keeps its tables", () => {
    const ctx = setup(true);
    protect(ctx);
    const before = JSON.stringify(ctx.luckysheetfile[0]);
    const refused = (change, result) => {
      ctx.protectionAlert = undefined;
      expect(change()).toBe(result);
      expect(ctx.protectionAlert).toBeDefined();
      expect(JSON.stringify(ctx.luckysheetfile[0])).toBe(before);
    };
    refused(() => resizeTable(ctx, "Table1", range(6)), "protected");
    refused(
      () => setTableOptions(ctx, "Table1", { bandedRows: false }),
      "protected"
    );
    refused(() => setTableTotalFunction(ctx, "Table1", 1, "max"), "protected");
    refused(() => setTableFilterButton(ctx, "Table1", false), false);
  });
  test("typing next to a table does not extend it", () => {
    const ctx = setup();
    protect(ctx);
    ctx.luckysheetfile[0].data[4][0] = { lo: 0 };
    input(ctx, "A5", "Bag");
    expect(findTable(ctx, "Table1").table.range).toEqual(range(3));
    expect(ctx.protectionAlert).toBeUndefined();
    ctx.luckysheetfile[0].data[1][1] = { v: 2, m: "2", lo: 0 };
    input(ctx, "B2", "=1+1");
    expect(value(ctx, "B3")).toBe(1);
    expect(fillCalculatedColumn(ctx, "Table1", 1, 1)).toBe(false);
  });
  test("slicers filter only where filtering is allowed", () => {
    const ctx = setup();
    const [slicer] = addTableSlicers(ctx, "Table1", ["Item"]);
    protect(ctx);
    expect(selectSlicerItem(ctx, slicer.name, "Pen", false)).toBe(false);
    expect(removeSlicer(ctx, slicer.name)).toBe(false);
    ctx.config.authority = { sheet: 1, filter: 1 };
    expect(selectSlicerItem(ctx, slicer.name, "Pen", false)).toBe(true);
    ctx.config.authority = { sheet: 1 };
    expect(clearSlicerFilter(ctx, slicer.name)).toBe(false);
    // filters are reapplied whatever is allowed
    expect(setTableColumnFilter(ctx, "Table1", 0, null)).toBe(true);
  });
  test("the fixes of error checking leave locked cells alone", () => {
    const ctx = makeContext();
    input(ctx, "A1", "'5");
    ["1", "2", "3"].forEach((v, r) => input(ctx, `C${r + 1}`, v));
    input(ctx, "D1", "=C1*2");
    input(ctx, "D2", "=C1*3");
    input(ctx, "D3", "=C3*2");
    ctx.luckysheetfile[0].data[0][3].lo = 0;
    protect(ctx);
    expect(convertToNumber(ctx, 0, 0)).toBe(false);
    expect(copyFormulaFromSource(ctx, 1, 3)).toBe(false);
    lockCell(ctx, 0, 3);
    expect(cell(ctx, "D1").lo).toBe(0);
    expect(cell(ctx, "D2").f).toBe("=C1*3");
    expect(cell(ctx, "A1").v).toBe("5");
  });
});
