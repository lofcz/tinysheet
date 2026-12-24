import { input, makeContext, value, values } from "../formula/helpers";
import {
  checkPivotUpdate,
  computePivot,
  createPivotTable,
  findPivotTable,
  getPivotData,
  getPivotTables,
  pivotFieldItems,
  pivotMoveField,
  updatePivotTable,
} from "../../src/modules/pivot";
import {
  convertTableToRange,
  createTable,
  setTableOptions,
} from "../../src/modules/tables";
import { deleteRowCol, insertRowCol } from "../../src/modules/rowcol";
import { moveCellRange } from "../../src/modules/moveCells";
import { copySheet } from "../../src/api/sheet";
import { checkProtection } from "../../src/modules/protection";
import { getSpillObstructingCells } from "../../src/modules/spill";
import { deleteCells, insertCells } from "../../src/modules/shiftCells";
import { applySubtotals } from "../../src/modules/subtotal";

const SUM = { field: "Sales", aggregate: "sum" };
const COUNT = { field: "Sales", aggregate: "count" };

function setup(rows, patch, anchor = { r: 2, c: 1 }) {
  const ctx = makeContext({ rows: 40, cols: 12 });
  rows.forEach((row, r) =>
    row.forEach((v, c) => {
      if (v != null) input(ctx, `${"ABCDEF"[c]}${r + 1}`, String(v));
    })
  );
  const source = {
    sheetId: "id_1",
    range: { row: [0, rows.length - 1], column: [0, rows[0].length - 1] },
  };
  const { pivot, error } = createPivotTable(ctx, source, {
    newSheet: false,
    sheetId: "id_2",
    anchor,
  });
  expect(error).toBeUndefined();
  if (patch) {
    expect(updatePivotTable(ctx, "id_2", pivot.id, patch)).toEqual({});
  }
  return {
    ctx,
    id: pivot.id,
    now: () => findPivotTable(ctx, "id_2", pivot.id),
  };
}

const SALES = [
  ["Region", "Product", "Sales"],
  ["East", "Pen", 10],
  ["East", "Book", 20],
  ["West", "Pen", 30],
];

const labels = (ctx, id, field = "Name") =>
  pivotFieldItems(ctx, findPivotTable(ctx, "id_2", id), field).map(
    (i) => i.label
  );

describe("order of the items", () => {
  test("texts are ordered by language, not by character code", () => {
    const { ctx, id } = setup(
      [["Name"], ["Zorn"], ["Émile"], ["eva"], ["Adam"]],
      { rows: ["Name"] }
    );
    expect(labels(ctx, id)).toEqual(["Adam", "Émile", "eva", "Zorn"]);
    expect(values(ctx, "B4", "B7", "id_2").flat()).toEqual([
      "Adam",
      "Émile",
      "eva",
      "Zorn",
    ]);
  });
  test("months and weekdays are in the order of the year and the week", () => {
    const { ctx, id } = setup(
      [["Name"], ["Mar"], ["Apr"], ["Total"], ["May"], ["Jan"]],
      { rows: ["Name"] }
    );
    expect(labels(ctx, id)).toEqual(["Jan", "Mar", "Apr", "May", "Total"]);
    updatePivotTable(ctx, "id_2", id, { fields: { Name: { sort: "desc" } } });
    expect(values(ctx, "B4", "B8", "id_2").flat()).toEqual([
      "Total",
      "May",
      "Apr",
      "Mar",
      "Jan",
    ]);
  });
});

describe("label filters", () => {
  const shown = (rows, labelFilter) => {
    const { ctx, now, id } = setup(rows, { rows: ["Name"] });
    updatePivotTable(ctx, "id_2", id, { fields: { Name: { labelFilter } } });
    return [...computePivot(ctx, now()).built.rowTree.children.values()].map(
      (n) => n.item.label
    );
  };
  test("? and * are wildcards", () => {
    const rows = [["Name"], ["Pen"], ["Pencil"], ["Pin"], ["a*b"]];
    expect(shown(rows, { op: "equals", value: "p?n" })).toEqual(["Pen", "Pin"]);
    expect(shown(rows, { op: "beginsWith", value: "p*c" })).toEqual(["Pencil"]);
    expect(shown(rows, { op: "contains", value: "~*" })).toEqual(["a*b"]);
    expect(shown(rows, { op: "notContains", value: "?n" })).toEqual(["a*b"]);
  });
  test("numbers and dates compare by value, whatever they look like", () => {
    const numbers = [["Name"], ["1,500"], ["900"], ["12,000"]];
    expect(shown(numbers, { op: "greaterThan", value: "1000" })).toEqual([
      "1,500",
      "12,000",
    ]);
    const dates = [["Name"], ["2024-01-05"], ["2023-11-20"], ["2024-10-01"]];
    expect(
      shown(dates, { op: "between", value: "2024-01-01", value2: "2024-06-30" })
    ).toHaveLength(1);
  });
});

describe("settings", () => {
  test("sorting and filters by a value follow their value field", () => {
    const { ctx, id, now } = setup(SALES, {
      rows: ["Region", "Product"],
      values: [COUNT, SUM],
      fields: {
        Region: { sortByValue: 1, sort: "desc" },
        Product: {
          valueFilter: { op: "greaterThan", valueIndex: 1, value: 1 },
        },
      },
    });
    updatePivotTable(
      ctx,
      "id_2",
      id,
      pivotMoveField(now(), "Sales", { area: "values", index: 0 }, null)
    );
    expect(now().fields.Region).toEqual({ sortByValue: 0, sort: "desc" });
    expect(now().fields.Product.valueFilter.valueIndex).toBe(0);
    // changed in place: still sorted by it
    updatePivotTable(ctx, "id_2", id, {
      values: [{ ...SUM, aggregate: "max" }],
    });
    expect(now().fields.Region.sortByValue).toBe(0);
    updatePivotTable(ctx, "id_2", id, { values: [] });
    expect(now().fields).toEqual({ Region: {}, Product: {} });
  });
  test("two reports of a sheet cannot have the same name", () => {
    const { ctx, id } = setup(SALES);
    const other = createPivotTable(
      ctx,
      { sheetId: "id_1", range: { row: [0, 3], column: [0, 2] } },
      { newSheet: false, sheetId: "id_2", anchor: { r: 2, c: 7 } }
    ).pivot;
    const patch = { name: other.name.toLowerCase() };
    expect(checkPivotUpdate(ctx, "id_2", id, patch)).toBe("duplicateName");
    expect(updatePivotTable(ctx, "id_2", id, patch).error).toBe(
      "duplicateName"
    );
    expect(updatePivotTable(ctx, "id_2", id, { name: "Mine" })).toEqual({});
  });
  test("tabular form: the first value is on the row of its item", () => {
    const { ctx } = setup(SALES, {
      rows: ["Region"],
      values: [SUM, COUNT],
      options: { layout: "tabular", valuesOnRows: true, grandTotalRow: false },
    });
    expect(values(ctx, "B4", "D7", "id_2")).toEqual([
      ["East", "Sum of Sales", 30],
      [undefined, "Count of Sales", 2],
      ["West", "Sum of Sales", 30],
      [undefined, "Count of Sales", 1],
    ]);
  });
  test("GETPIVOTDATA wants the outer items of an inner one", () => {
    const { ctx } = setup(SALES, {
      rows: ["Region", "Product"],
      values: [SUM],
    });
    const get = (...pairs) => getPivotData(ctx, "id_2", 2, 1, "Sales", pairs);
    expect(get(["Region", "East"], ["Product", "Pen"])).toBe(10);
    expect(get(["Product", "Pen"])).toBe("#REF!");
  });
});

describe("the source of a report", () => {
  const tableSetup = () => {
    const s = setup(SALES);
    createTable(
      s.ctx,
      "id_1",
      { row: [0, 3], column: [0, 2] },
      { hasHeaders: true, name: "Data" }
    );
    const table = s.ctx.luckysheetfile[0].tables[0].name;
    expect(
      updatePivotTable(s.ctx, "id_2", s.id, {
        source: { table },
        rows: ["Region"],
        values: [SUM],
      })
    ).toEqual({});
    return { ...s, table };
  };
  test("follows the name of its table, and its cells once converted", () => {
    const { ctx, id, now, table } = tableSetup();
    setTableOptions(ctx, table, { name: "Orders" });
    expect(now().source).toEqual({ table: "Orders" });
    expect(checkPivotUpdate(ctx, "id_2", id)).toBeNull();
    convertTableToRange(ctx, "Orders");
    expect(now().source).toEqual({
      sheetId: "id_1",
      range: { row: [0, 3], column: [0, 2] },
    });
    expect(checkPivotUpdate(ctx, "id_2", id)).toBeNull();
  });
  test("a table without its header row has its column names", () => {
    const { ctx, id, table } = tableSetup();
    setTableOptions(ctx, table, { headerRow: false });
    expect(updatePivotTable(ctx, "id_2", id, {})).toEqual({});
    expect(values(ctx, "B4", "C6", "id_2")).toEqual([
      ["East", 30],
      ["West", 30],
      ["Grand Total", 60],
    ]);
  });
  test("is gone with its cells, and moves to another sheet with them", () => {
    const a = setup(SALES);
    deleteRowCol(a.ctx, { type: "row", start: 0, end: 5, id: "id_1" });
    expect(checkPivotUpdate(a.ctx, "id_2", a.id)).toBe("source");
    const b = setup(SALES);
    moveCellRange(
      b.ctx,
      { sheetId: "id_1", range: { row: [0, 3], column: [0, 2] } },
      { sheetId: "id_2", row: 25, column: 0 }
    );
    expect(b.now().source).toEqual({
      sheetId: "id_2",
      range: { row: [25, 28], column: [0, 2] },
    });
  });
});

describe("the cells of a report", () => {
  // B3:C6
  const report = () => setup(SALES, { rows: ["Region"], values: [SUM] });
  const refused = (ctx, change) => {
    const before = JSON.stringify(ctx.luckysheetfile[1].data);
    ctx.protectionAlert = undefined;
    change();
    expect(ctx.protectionAlert.message).toBe(
      "You can't change this part of a PivotTable."
    );
    expect(JSON.stringify(ctx.luckysheetfile[1].data)).toBe(before);
  };
  test("rows, columns and cells do not come between them", () => {
    const { ctx, now } = report();
    ctx.currentSheetId = "id_2";
    const op = { id: "id_2", count: 1, direction: "lefttop" };
    refused(ctx, () => insertRowCol(ctx, { ...op, type: "row", index: 4 }));
    refused(ctx, () => insertRowCol(ctx, { ...op, type: "column", index: 2 }));
    refused(ctx, () =>
      deleteRowCol(ctx, { id: "id_2", type: "row", start: 4, end: 9 })
    );
    refused(ctx, () =>
      insertCells(ctx, { row: [0, 0], column: [1, 1] }, "down", "id_2")
    );
    refused(ctx, () =>
      deleteCells(ctx, { row: [3, 3], column: [0, 0] }, "left", "id_2")
    );
    // in front of the report it moves
    insertRowCol(ctx, { ...op, type: "row", index: 2 });
    expect(now().output.row).toEqual([3, 6]);
    insertCells(ctx, { row: [0, 0], column: [0, 5] }, "down", "id_2");
    expect(now().output.row).toEqual([4, 7]);
  });
  test("the report is deleted with its rows", () => {
    const { ctx } = report();
    deleteRowCol(ctx, { id: "id_2", type: "row", start: 1, end: 8 });
    expect(getPivotTables(ctx, "id_2")).toEqual([]);
  });
  test("a report moves whole, also to another sheet", () => {
    const { ctx, id, now } = report();
    ctx.currentSheetId = "id_2";
    const source = (r1, r2) => ({
      sheetId: "id_2",
      range: { row: [r1, r2], column: [1, 2] },
    });
    refused(ctx, () =>
      moveCellRange(ctx, source(3, 5), { sheetId: "id_2", row: 10, column: 1 })
    );
    moveCellRange(ctx, source(2, 5), { sheetId: "id_2", row: 3, column: 1 });
    expect(now().output.row).toEqual([3, 6]);
    expect(now().anchor).toEqual({ r: 3, c: 1 });
    moveCellRange(ctx, source(3, 6), { sheetId: "id_1", row: 10, column: 4 });
    expect(getPivotTables(ctx, "id_2")).toEqual([]);
    const moved = findPivotTable(ctx, "id_1", id);
    expect(moved.anchor).toEqual({ r: 10, c: 4 });
    expect(value(ctx, "E12", "id_1")).toBe("East");
    expect(updatePivotTable(ctx, "id_1", id, {})).toEqual({});
  });
  test("they are not edited, nor crossed by subtotals", () => {
    const { ctx } = report();
    const cells = [{ row: [5, 9], column: [0, 1] }];
    expect(checkProtection(ctx, "editCells", cells, "id_2")).toBe(false);
    expect(checkProtection(ctx, "editCells", cells, "id_1")).toBe(true);
    ctx.currentSheetId = "id_2";
    ["K", "a", "b"].forEach((v, r) => input(ctx, `G${r + 3}`, v, "id_2"));
    ["V", "1", "2"].forEach((v, r) => input(ctx, `H${r + 3}`, v, "id_2"));
    refused(ctx, () =>
      expect(
        applySubtotals(
          ctx,
          {
            range: { row: [2, 4], column: [6, 7] },
            groupBy: 6,
            fn: "sum",
            columns: [7],
          },
          "id_2"
        ).error
      ).toBe("protected")
    );
  });
  test("a formula does not spill into them, empty or not", () => {
    const { ctx, id } = setup([
      ["Region", "Product", "Sales"],
      ["East", "Pen", 10],
      ["West", "Cup", 30],
    ]);
    updatePivotTable(ctx, "id_2", id, {
      rows: ["Region"],
      columns: ["Product"],
      values: [SUM],
    });
    // East has no cups and West no pens: C5 and D6 are empty
    ctx.currentSheetId = "id_2";
    expect(values(ctx, "B5", "D6", "id_2")).toEqual([
      ["East", undefined, 10],
      ["West", 30, undefined],
    ]);
    input(ctx, "D1", "=ROW(A1:A6)", "id_2");
    expect(value(ctx, "D1", "id_2")).toBe("#SPILL!");
    expect(value(ctx, "D6", "id_2")).toBeUndefined();
    expect(getSpillObstructingCells(ctx, 0, 3, "id_2")).toHaveLength(4);
    input(ctx, "G1", "=ROW(A1:A6)", "id_2");
    expect(value(ctx, "G6", "id_2")).toBe(6);
  });
  test("the copy of a sheet has reports of its own", () => {
    const { ctx, id } = report();
    copySheet(ctx, "id_2");
    const all = getPivotTables(ctx);
    expect(all).toHaveLength(2);
    expect(new Set(all.map((p) => p.pivot.id)).size).toBe(2);
    expect(all.some((p) => p.pivot.id === id)).toBe(true);
  });
});
