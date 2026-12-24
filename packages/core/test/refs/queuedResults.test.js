import { cellAt, makeHost, type, val } from "../editing/historyHarness";
import { updateCell } from "../../src/modules/cell";
import { deleteRowCol, insertRowCol } from "../../src/modules/rowcol";
import { deleteCells, insertCells } from "../../src/modules/shiftCells";
import { mergeCells } from "../../src/modules/merge";
import { moveCellRange } from "../../src/modules/moveCells";
import { removeDuplicates } from "../../src/modules/removeDuplicates";
import { sortRange } from "../../src/modules/sort";

const id = "id_1";
const a5 = { row: [4, 4], column: [0, 0] };

/** A1 is an input, B5 reads it, B6 is a text, A8:A10 a list with formulas. */
function sheet() {
  const host = makeHost();
  type(host, "A1", "1");
  type(host, "B5", "=A1*2");
  type(host, "B6", "text");
  type(host, "A8", "=5+$A$1");
  type(host, "A9", "3");
  type(host, "A10", "3");
  return host;
}

test.each([
  [
    "rows inserted",
    (d) =>
      insertRowCol(d, {
        type: "row",
        index: 2,
        count: 1,
        direction: "lefttop",
        id,
      }),
    { B5: undefined, B6: 20, B7: "text" },
  ],
  [
    "rows deleted",
    (d) => deleteRowCol(d, { type: "row", start: 2, end: 2, id }),
    { B4: 20, B5: "text" },
  ],
  [
    "cells inserted",
    (d) => insertCells(d, a5, "right"),
    { B5: undefined, C5: 20, B6: "text" },
  ],
  [
    "cells deleted",
    (d) => deleteCells(d, a5, "left"),
    { A5: 20, B5: undefined, B6: "text" },
  ],
  [
    "cells moved",
    (d) =>
      moveCellRange(
        d,
        { sheetId: id, range: { row: [4, 5], column: [1, 1] } },
        { sheetId: id, row: 5, column: 1 }
      ),
    { B5: undefined, B6: 20, B7: "text" },
  ],
  [
    "cells merged",
    (d) => mergeCells(d, id, [{ row: [4, 5], column: [0, 1] }], "merge-all"),
    { A5: 20, B5: undefined, B6: undefined },
  ],
  [
    "a list sorted",
    (d) =>
      sortRange(d, {
        range: { row: [7, 9], column: [0, 0] },
        levels: [{ index: 0, order: "asc" }],
      }),
    { A8: 3, A9: 3, A10: 15, B5: 20 },
  ],
  [
    "duplicates removed",
    (d) =>
      removeDuplicates(d, {
        range: { row: [7, 9], column: [0, 0] },
        columns: [0],
      }),
    { A8: 15, A9: 3, A10: undefined, B5: 20 },
  ],
])("%s after an entry in the same update", (_what, change, expected) => {
  const host = sheet();
  host.act((d) => {
    updateCell(d, 0, 0, { innerText: "10", innerHTML: "10" }, "10");
    change(d);
  });
  Object.entries(expected).forEach(([a1, value]) =>
    expect([a1, val(host.ctx, a1)]).toEqual([a1, value])
  );
  host.undo();
  expect(val(host.ctx, "B5")).toBe(2);
  expect(cellAt(host.ctx, "B6").v).toBe("text");
  expect(val(host.ctx, "A8")).toBe(6);
});

test.each([
  [
    "the same update",
    (host, steps) => host.act((d) => steps.forEach((s) => s(d))),
  ],
  ["the next one", (host, steps) => steps.forEach((s) => host.act(s))],
])("a sum is not counted twice when rows are inserted in %s", (_when, run) => {
  const host = makeHost();
  type(host, "C3", "6");
  type(host, "C6", "=SUM($A$1:$C$5)");
  run(host, [
    (d) => mergeCells(d, id, [{ row: [2, 2], column: [1, 2] }], "merge-all"),
    (d) =>
      insertRowCol(d, {
        type: "row",
        index: 1,
        count: 3,
        direction: "lefttop",
        id,
      }),
  ]);
  expect(cellAt(host.ctx, "C9").f).toBe("=SUM($A$1:$C$8)");
  expect(val(host.ctx, "C9")).toBe(6);
});
