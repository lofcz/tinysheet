/** SUBTOTAL follows the rows that are hidden and shown, however that is done. */
import { makeHost, sheetOf, type, val } from "../editing/historyHarness";
import { api } from "../../src";
import { handleOverlayMouseUp } from "../../src/events/mouse";
import {
  advancedFilter,
  clearAdvancedFilter,
} from "../../src/modules/advancedFilter";
import { hideSelected, showSelected } from "../../src/modules/rowcol";
import {
  mirrorGroupedSheetEdits,
  toggleSheetInGroup,
} from "../../src/modules/sheet";
import { setTableColumnFilter } from "../../src/modules/tableFilter";
import { createTable } from "../../src/modules/tables";

const id = "id_1";
const select = (d, row) => {
  d.luckysheet_select_save = [
    { row, column: [0, 0], row_focus: row[0], column_focus: 0 },
  ];
};

/** A2:A5 holds 1, 2, 4, 8 below a heading; D1 all, E1 the visible ones. */
function sheet(sheetId = id) {
  const host = makeHost();
  ["n", "1", "2", "4", "8"].forEach((v, r) =>
    type(host, `A${r + 1}`, v, sheetId)
  );
  type(host, "D1", "=SUBTOTAL(9,A2:A5)", sheetId);
  type(host, "E1", "=SUBTOTAL(109,A2:A5)", sheetId);
  return host;
}

const sums = (host, sheetId = id) =>
  ["D1", "E1"].map((a1) => val(host.ctx, a1, sheetId));

/** Drags the lower border of row 3 by `dy`. */
function dragBorder(d, dy) {
  const div = () => document.createElement("div");
  d.luckysheet_rows_change_size = true;
  d.luckysheet_rows_change_size_start = [100, 2];
  handleOverlayMouseUp(
    d,
    { undoList: [], redoList: [] },
    {},
    { clientX: 0, clientY: 100 + dy, button: 0 },
    div(),
    div(),
    div(),
    div(),
    div()
  );
}

test.each([
  [
    "the command",
    (d) => {
      select(d, [2, 2]);
      hideSelected(d, "row");
    },
    (d) => showSelected(d, "row"),
  ],
  [
    "the API",
    (d) => api.hideRowOrColumn(d, ["2"], "row"),
    (d) => api.showRowOrColumn(d, ["2"], "row"),
  ],
  ["dragging its border", (d) => dragBorder(d, -90), (d) => dragBorder(d, 30)],
])("a row hidden and shown with %s", (_how, hide, show) => {
  const host = sheet();
  host.act(hide);
  expect(sheetOf(host.ctx).config.rowhidden).toEqual({ 2: 0 });
  expect(sums(host)).toEqual([15, 13]);
  host.act(show);
  expect(sums(host)).toEqual([15, 15]);
  host.undo();
  expect(sums(host)).toEqual([15, 13]);
});

test("rows that an advanced filter hides are in no subtotal", () => {
  const host = sheet();
  type(host, "G1", "n");
  type(host, "G2", ">3");
  host.act((d) =>
    advancedFilter(d, {
      list: { row: [0, 4], column: [0, 0] },
      criteria: { row: [0, 1], column: [6, 6] },
    })
  );
  expect(sums(host)).toEqual([12, 12]);
  host.act((d) => clearAdvancedFilter(d));
  expect(sums(host)).toEqual([15, 15]);
});

test("rows that the filter of a table hides are in no subtotal", () => {
  const host = sheet();
  host.act((d) => createTable(d, id, { row: [0, 4], column: [0, 0] }));
  host.act((d) =>
    setTableColumnFilter(d, "Table1", 0, { type: "values", hidden: ["1", "2"] })
  );
  expect(sums(host)).toEqual([12, 12]);
});

test("a row hidden in grouped sheets", () => {
  const host = sheet("id_2");
  host.act((d) => toggleSheetInGroup(d, "id_2"), { noHistory: true });
  const base = host.ctx;
  host.act((d) => {
    select(d, [2, 2]);
    hideSelected(d, "row");
    mirrorGroupedSheetEdits(base, d);
  });
  expect(sums(host, "id_2")).toEqual([15, 13]);
});

test("rows hidden in the sheet that is shown count in another one", () => {
  const host = sheet("id_2");
  host.act((d) => {
    select(d, [2, 2]);
    hideSelected(d, "row");
  });
  type(host, "A2", "3", "id_2");
  expect(sums(host, "id_2")).toEqual([17, 17]);
});
