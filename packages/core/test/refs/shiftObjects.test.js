import { makeHost, sheetOf, type } from "../editing/historyHarness";
import { createFilter } from "../../src/modules/filter";
import { insertCells } from "../../src/modules/shiftCells";
import { insertSparklines } from "../../src/modules/sparkline";
import { createDataTable } from "../../src/modules/whatIf";

test("a sparkline at the end of the sheet stays on it", () => {
  const host = makeHost({ rows: 12, cols: 8 });
  host.act((d) => {
    insertSparklines(d, { type: "line", data: "A1:C1", location: "D12" });
  });
  host.act((d) => insertCells(d, { row: [2, 3], column: [3, 3] }, "down"));
  const { data, sparklineGroups } = sheetOf(host.ctx);
  expect(sparklineGroups[0].sparklines[0].r).toBe(13);
  expect(data.length).toBeGreaterThan(13);
});

test("the rows of a filter stay on the sheet", () => {
  const host = makeHost({ rows: 12, cols: 8 });
  type(host, "B1", "n");
  host.select("B1", "B12");
  host.act((d) => createFilter(d));
  host.act((d) => insertCells(d, { row: [2, 3], column: [1, 1] }, "down"));
  const { data, filter_select } = sheetOf(host.ctx);
  expect(filter_select.row).toEqual([0, 13]);
  expect(data.length).toBeGreaterThan(13);
});

test("an empty data table at the end of the sheet stays on it", () => {
  const host = makeHost({ rows: 12, cols: 8 });
  host.act((d) => {
    createDataTable(d, {
      range: { row: [8, 11], column: [6, 7] },
      colInput: { r: 0, c: 0 },
    });
  });
  host.act((d) => insertCells(d, { row: [9, 11], column: [2, 3] }, "right"));
  const { data, dataTables } = sheetOf(host.ctx);
  expect(dataTables[0].range.column).toEqual([8, 9]);
  expect(data[0].length).toBeGreaterThan(9);
});
