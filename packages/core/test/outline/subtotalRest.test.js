import {
  cellAt,
  makeHost,
  sheetOf,
  type,
  val,
} from "../editing/historyHarness";
import { applySubtotals, removeSubtotals } from "../../src/modules/subtotal";
import { registerReferenceAdjuster } from "../../src/modules/refAdjust";
import { createFilter } from "../../src/modules/filter";
import { createDataTable } from "../../src/modules/whatIf";
import { insertRowCol } from "../../src/modules/rowcol";

const LIST = [
  ["Region", "Qty"],
  ["East", "1"],
  ["East", "2"],
  ["West", "3"],
];
const range = { row: [0, 3], column: [0, 1] };
const subtotal = (host) =>
  host.act((d) =>
    applySubtotals(d, { range, groupBy: 0, fn: "sum", columns: [1] })
  );

function list() {
  const host = makeHost();
  LIST.forEach(([a, b], r) => {
    type(host, `A${r + 1}`, a);
    type(host, `B${r + 1}`, b);
  });
  return host;
}

describe("Data › Subtotal and the rest of the sheet", () => {
  test("formulas that read the list count the new rows", () => {
    const host = list();
    type(host, "D1", "=SUM(B:B)");
    type(host, "A1", "=COUNTA(Sheet1!A2:A12)", "id_2");
    subtotal(host);
    // 1 + 2 + 3, the subtotals 3 and 3, the grand total 6
    expect(val(host.ctx, "D1")).toBe(18);
    expect(val(host.ctx, "A1", "id_2")).toBe(6);
  });

  test("subtotals add up formulas that count the new labels", () => {
    const host = list();
    type(host, "B2", "=COUNTA(A3:A12)");
    subtotal(host);
    // East and West, a total of each and the grand total
    expect(val(host.ctx, "B2")).toBe(5);
    expect(val(host.ctx, "B4")).toBe(7);
  });

  test("the filter in use grows with its range", () => {
    const host = list();
    host.select("A1", "B4");
    host.act((d) => createFilter(d));
    subtotal(host);
    const { filter_select } = sheetOf(host.ctx);
    expect(filter_select.row[1]).toBeGreaterThan(3);
    expect(host.ctx.luckysheet_filter_save).toEqual(filter_select);
  });

  test("a data table beside the list refuses the new rows", () => {
    const host = list();
    host.act((d) => {
      createDataTable(d, {
        range: { row: [0, 5], column: [3, 4] },
        colInput: { r: 8, c: 0 },
      });
    });
    subtotal(host);
    expect(host.ctx.warnDialog).toBe("Cannot change part of a data table.");
    expect(sheetOf(host.ctx).data).toHaveLength(12);
    expect(cellAt(host.ctx, "A4").v).toBe("West");
  });
});

test("a sheet of many rows keeps them", () => {
  const rows = 9000;
  const host = makeHost({ rows, cols: 2 });
  host.act((d) => {
    const { data } = d.luckysheetfile[0];
    for (let r = 0; r < rows; r += 1) data[r][0] = { v: r, m: `${r}` };
  });
  host.act((d) =>
    applySubtotals(d, {
      range: { row: [0, 3], column: [0, 1] },
      groupBy: 1,
      fn: "sum",
      columns: [0],
    })
  );
  const after = sheetOf(host.ctx).data;
  expect(after).toHaveLength(rows + 2);
  expect(after[4][0]).toMatchObject({ f: "=SUBTOTAL(9,A2:A4)", v: 6 });
  expect(after[rows + 1][0].v).toBe(rows - 1);
  host.undo();
  expect(sheetOf(host.ctx).data).toHaveLength(rows);
  expect(val(host.ctx, "A5")).toBe(4);
});

test("the rows of all groups come and go in one structural change", () => {
  const rows = 3000;
  const host = makeHost({ rows, cols: 3 });
  host.act((d) => {
    const { data } = d.luckysheetfile[0];
    for (let r = 0; r < rows; r += 1) {
      data[r] = [{ v: `g${r >> 1}`, m: "" }, { v: 1, m: "1" }, null];
    }
  });
  const changes = [];
  const unregister = registerReferenceAdjuster("test", (_ctx, change) => {
    changes.push(change.type);
  });
  const list = { row: [0, rows - 1], column: [0, 1] };
  host.act((d) =>
    applySubtotals(d, { range: list, groupBy: 0, fn: "sum", columns: [1] })
  );
  const { data } = sheetOf(host.ctx);
  // the header is one of the first pair
  expect(data).toHaveLength(rows + 1500 + 1);
  expect(data[data.length - 1][1].v).toBe(rows - 1);
  host.act((d) => {
    removeSubtotals(d, { row: [0, data.length - 1], column: [0, 1] });
  });
  unregister();
  expect(sheetOf(host.ctx).data).toHaveLength(rows);
  expect(changes).toEqual(["insert", "delete"]);
});

test("a data table does not hold the rows of other sheets", () => {
  const host = list();
  host.act((d) => {
    createDataTable(d, {
      range: { row: [0, 5], column: [3, 4] },
      colInput: { r: 8, c: 0 },
    });
  });
  host.act((d) =>
    insertRowCol(d, {
      type: "row",
      index: 2,
      count: 1,
      direction: "lefttop",
      id: "id_2",
    })
  );
  expect(host.ctx.warnDialog).toBeUndefined();
  expect(sheetOf(host.ctx, "id_2").data).toHaveLength(13);
});
