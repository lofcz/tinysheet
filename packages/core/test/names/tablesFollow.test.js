import { cell, input, makeContext, value } from "../formula/helpers";
import {
  createTable,
  onTableCellEdited,
  setTableOptions,
  uniqueColumnNames,
} from "../../src/modules/tables";
import { computePivot } from "../../src/modules/pivot";
import { insertRowCol, deleteRowCol } from "../../src/modules/rowcol";
import { moveCellRange } from "../../src/modules/moveCells";
import { renameSheet } from "../../src/modules/sheet";

const insert = (ctx, type, index, count = 1) =>
  insertRowCol(ctx, { type, index, count, direction: "lefttop", id: "id_1" });
const tableOf = (ctx, i = 0) => ctx.luckysheetfile[0].tables[i];

/** Table1 on A3:B6 with B = `formula` (given for row 4) in every row. */
function calculated(formula) {
  const ctx = makeContext();
  input(ctx, "A3", "Qty");
  input(ctx, "B3", "Total");
  ["1", "2", "3"].forEach((v, i) => input(ctx, `A${i + 4}`, v));
  input(ctx, "F1", "10");
  createTable(ctx, "id_1", { row: [2, 5], column: [0, 1] });
  input(ctx, "B4", formula);
  expect(tableOf(ctx).columns[1].calculatedFormula).toBe(formula);
  return ctx;
}

describe("the formula of a calculated column follows structural changes", () => {
  const formulaOf = (ctx) => tableOf(ctx).columns[1].calculatedFormula;

  test("a column inserted before a cell it reads", () => {
    const ctx = calculated("=A4*$F$1");
    insert(ctx, "column", 3);
    expect(formulaOf(ctx)).toBe("=A4*$G$1");
    // and so does a row the table gains later
    input(ctx, "A7", "4");
    expect(cell(ctx, "B7").f).toBe("=A7*$G$1");
    expect(value(ctx, "B7")).toBe(40);
  });

  test("rows inserted above, and as the first data row", () => {
    const ctx = calculated("=A4*$F$1");
    insert(ctx, "row", 0, 2);
    expect(formulaOf(ctx)).toBe("=A6*$F$3");
    insert(ctx, "row", 5);
    expect(formulaOf(ctx)).toBe("=A6*$F$3");
    expect(cell(ctx, "B6").f).toBe("=A6*$F$3");
    expect(cell(ctx, "B7").f).toBe("=A7*$F$3");
  });

  test("the first data row deleted", () => {
    const ctx = calculated("=A4*$F$1");
    deleteRowCol(ctx, { type: "row", start: 3, end: 3, id: "id_1" });
    expect(formulaOf(ctx)).toBe("=A4*$F$1");
    expect(cell(ctx, "B4").f).toBe("=A4*$F$1");
  });

  test("a cell it reads moved, the table moved, a sheet renamed", () => {
    const ctx = calculated("=A4*$F$1+'My Sheet'!$A$1");
    moveCellRange(
      ctx,
      { sheetId: "id_1", range: { row: [0, 0], column: [5, 5] } },
      { sheetId: "id_1", row: 1, column: 6 }
    );
    expect(formulaOf(ctx)).toBe("=A4*$G$2+'My Sheet'!$A$1");
    renameSheet(ctx, "id_2", "Rates");
    expect(formulaOf(ctx)).toBe("=A4*$G$2+Rates!$A$1");
    moveCellRange(
      ctx,
      { sheetId: "id_1", range: { row: [2, 5], column: [0, 1] } },
      { sheetId: "id_2", row: 4, column: 2 }
    );
    const [table] = ctx.luckysheetfile[1].tables;
    expect(table.columns[1].calculatedFormula).toBe(
      "=C6*Sheet1!$G$2+Rates!$A$1"
    );
    expect(cell(ctx, "D6", "id_2").f).toBe("=C6*Sheet1!$G$2+Rates!$A$1");
  });
});

test("a column name starting with @ is escaped", () => {
  const ctx = makeContext();
  input(ctx, "A1", "@home");
  input(ctx, "A2", "3");
  input(ctx, "A3", "4");
  createTable(ctx, "id_1", { row: [0, 2], column: [0, 0] });
  setTableOptions(ctx, "Table1", { totalRow: true });
  expect(cell(ctx, "A4").f).toBe("=SUBTOTAL(109,Table1['@home])");
  expect(value(ctx, "A4")).toBe(7);
});

test("a table does not grow over the table next to it", () => {
  const ctx = makeContext();
  [1, 2, 3, 4, 5, 6].forEach((r) => {
    input(ctx, `A${r}`, `a${r}`);
    input(ctx, `B${r}`, `b${r}`);
  });
  createTable(ctx, "id_1", { row: [0, 2], column: [0, 0] });
  createTable(ctx, "id_1", { row: [3, 5], column: [0, 0] });
  createTable(ctx, "id_1", { row: [0, 4], column: [1, 1] });
  input(ctx, "A4", "Renamed");
  input(ctx, "B2", "changed");
  onTableCellEdited(ctx, "id_1", 3, 0);
  onTableCellEdited(ctx, "id_1", 1, 1);
  expect([0, 1, 2].map((i) => tableOf(ctx, i).range)).toEqual([
    { row: [0, 2], column: [0, 0] },
    { row: [3, 5], column: [0, 0] },
    { row: [0, 4], column: [1, 1] },
  ]);
  expect(tableOf(ctx, 1).columns[0].name).toBe("Renamed");
});

describe("column names", () => {
  test("are made unique with the first free number", () => {
    expect(
      uniqueColumnNames(["a", "A", "a2", "a", "", "column5", " b ", "a3", "a"])
    ).toEqual([
      "a",
      "A2",
      "a22",
      "a3",
      "Column5",
      "column52",
      "b",
      "a32",
      "a4",
    ]);
  });

  test("of thousands of equal headers take linear time", () => {
    const start = Date.now();
    expect(new Set(uniqueColumnNames(Array(16384).fill("x"))).size).toBe(16384);
    const ctx = makeContext({ rows: 2, cols: 16384 });
    ctx.luckysheetfile[0].data.forEach((row, r) =>
      row.forEach((_c, c) => {
        row[c] = r ? { v: c } : { v: "x", m: "x" };
      })
    );
    const pivot = {
      id: "p",
      name: "P",
      source: { sheetId: "id_1", range: { row: [0, 1], column: [0, 16383] } },
      rows: [],
      columns: [],
      filters: [],
      values: [{ field: "x16384", aggregate: "sum" }],
      options: {},
    };
    const result = computePivot(ctx, pivot);
    expect(result.source.fields[16383].name).toBe("x16384");
    expect(Date.now() - start).toBeLessThan(5000);
  });
});
