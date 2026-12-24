import { makeHost } from "./historyHarness";
import { insertRowCol } from "../../src/modules/rowcol";

// Excel: Undo and Redo end the copy mode
test("undo and redo end a copy, whose cells may be others now", () => {
  const host = makeHost();
  const copyA5 = () =>
    host.act((d) => {
      d.luckysheet_copy_save = {
        dataSheetId: "id_1",
        copyRange: [{ row: [4, 4], column: [0, 0] }],
      };
      d.luckysheet_selection_range = d.luckysheet_copy_save.copyRange;
    });
  const op = {
    type: "row",
    index: 0,
    count: 1,
    direction: "lefttop",
    id: "id_1",
  };
  copyA5();
  host.act((d) => insertRowCol(d, op), { insertRowColOp: op });
  expect(host.ctx.luckysheet_copy_save.copyRange[0].row).toEqual([5, 5]);
  host.undo();
  expect(host.ctx.luckysheet_copy_save).toBeUndefined();
  expect(host.ctx.luckysheet_selection_range).toEqual([]);
  copyA5();
  host.redo();
  expect(host.ctx.luckysheet_copy_save).toBeUndefined();
});
