import { makeContext, input, cell, value, values } from "../formula/helpers";
import { createDataTable, recalcDataTables } from "../../src/modules/whatIf";
import {
  canDeleteSpans,
  deleteRowCol,
  insertRowCol,
} from "../../src/modules/rowcol";
import { deleteCells, insertCells } from "../../src/modules/shiftCells";
import { moveCellRange } from "../../src/modules/moveCells";

const id = "id_1";

/** Input B3; table D4:E6 with =B3*2 in E4, 1 and 2 in D5:D6; notes below. */
function setup() {
  const ctx = makeContext();
  input(ctx, "B3", "5");
  input(ctx, "E4", "=B3*2");
  input(ctx, "D5", "1");
  input(ctx, "D6", "2");
  createDataTable(ctx, {
    range: { row: [3, 5], column: [3, 4] },
    colInput: { r: 2, c: 1 },
  });
  input(ctx, "E7", "keep");
  return ctx;
}

const table = (ctx, i = 0) => ctx.luckysheetfile[i].dataTables?.[0];
const insertRow = (ctx, index) =>
  insertRowCol(ctx, { type: "row", index, count: 1, direction: "lefttop", id });

/** The table shows its values at the given corner and follows its input. */
function expectAlive(ctx, corner, from, to, inputCell) {
  recalcDataTables(ctx);
  expect(cell(ctx, corner).f).toBeDefined();
  expect(values(ctx, from, to)).toEqual([[2], [4]]);
  expect(value(ctx, inputCell)).toBe(5);
}

describe("data tables stay with their cells", () => {
  test("rows inserted and deleted above", () => {
    const ctx = setup();
    insertRow(ctx, 0);
    expect(table(ctx).range).toEqual({ row: [4, 6], column: [3, 4] });
    expect(table(ctx).colInput).toEqual({ r: 3, c: 1 });
    expectAlive(ctx, "E5", "E6", "E7", "B4");
    expect(value(ctx, "E8")).toBe("keep");
    deleteRowCol(ctx, { type: "row", start: 0, end: 1, id });
    expectAlive(ctx, "E3", "E4", "E5", "B2");
    expect(value(ctx, "E6")).toBe("keep");
  });

  test("columns inserted between the input and the table", () => {
    const ctx = setup();
    insertRowCol(ctx, {
      type: "column",
      index: 2,
      count: 2,
      direction: "lefttop",
      id,
    });
    expect(table(ctx).colInput).toEqual({ r: 2, c: 1 });
    expectAlive(ctx, "G4", "G5", "G6", "B3");
  });

  test("the whole table moved, also its input alone", () => {
    const ctx = setup();
    moveCellRange(
      ctx,
      { sheetId: id, range: { row: [3, 5], column: [3, 4] } },
      { sheetId: id, row: 0, column: 5 }
    );
    expectAlive(ctx, "G1", "G2", "G3", "B3");
    moveCellRange(
      ctx,
      { sheetId: id, range: { row: [2, 2], column: [1, 1] } },
      { sheetId: id, row: 9, column: 0 }
    );
    expectAlive(ctx, "G1", "G2", "G3", "A10");
  });

  test("cells shifted above the whole table", () => {
    const ctx = setup();
    expect(insertCells(ctx, { row: [0, 0], column: [3, 4] }, "down")).toBe(
      true
    );
    expectAlive(ctx, "E5", "E6", "E7", "B3");
    expect(value(ctx, "E8")).toBe("keep");
  });

  test("without its input, or on another sheet, only its values stay", () => {
    let ctx = setup();
    deleteRowCol(ctx, { type: "row", start: 2, end: 2, id });
    expect(table(ctx)).toBeUndefined();
    expect(values(ctx, "E4", "E5")).toEqual([[2], [4]]);
    ctx = setup();
    moveCellRange(
      ctx,
      { sheetId: id, range: { row: [3, 5], column: [3, 4] } },
      { sheetId: "id_2", row: 0, column: 0 }
    );
    expect(table(ctx)).toBeUndefined();
    expect(table(ctx, 1)).toBeUndefined();
    expect(values(ctx, "B2", "B3", "id_2")).toEqual([[2], [4]]);
  });

  test("deleted with its rows", () => {
    const ctx = setup();
    deleteRowCol(ctx, { type: "row", start: 4, end: 5, id });
    expect(table(ctx)).toBeUndefined();
    expect(value(ctx, "E5")).toBe("keep");
  });
});

describe("a part of a data table cannot change", () => {
  const refused = (change) => {
    const ctx = setup();
    const before = JSON.stringify(ctx.luckysheetfile[0].data);
    change(ctx);
    expect(ctx.warnDialog).toBe("Cannot change part of a data table.");
    expect(JSON.stringify(ctx.luckysheetfile[0].data)).toBe(before);
    expect(table(ctx).range).toEqual({ row: [3, 5], column: [3, 4] });
  };
  const E5 = { row: [4, 4], column: [4, 4] };

  test("cells deleted or inserted in it", () => {
    refused((ctx) => deleteCells(ctx, E5, "up"));
    refused((ctx) => deleteCells(ctx, E5, "left"));
    refused((ctx) => insertCells(ctx, { row: [5, 5], column: [4, 4] }, "down"));
    refused((ctx) =>
      insertCells(ctx, { row: [4, 4], column: [0, 0] }, "right")
    );
  });

  test("rows deleted or inserted in it", () => {
    refused((ctx) => insertRow(ctx, 5));
    refused((ctx) => deleteRowCol(ctx, { type: "row", start: 5, end: 5, id }));
    refused((ctx) =>
      expect(
        canDeleteSpans(ctx, "row", [
          [8, 8],
          [5, 5],
        ])
      ).toBe(false)
    );
  });

  test("a cell moved out of it", () => {
    refused((ctx) =>
      moveCellRange(
        ctx,
        { sheetId: id, range: E5 },
        { sheetId: id, row: 9, column: 0 }
      )
    );
  });
});
