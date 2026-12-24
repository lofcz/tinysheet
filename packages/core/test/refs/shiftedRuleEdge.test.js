import { expectUndoRedo, makeHost, sheetOf } from "../editing/historyHarness";
import { insertCells } from "../../src/modules/shiftCells";

const rule = (range) => ({
  type: "default",
  cellrange: [range],
  format: { cellColor: "#ff0000" },
  conditionName: "blanks",
  conditionRange: [],
  conditionValue: [],
});

function shifted({ validation, ranges, range, direction, prepare }) {
  const host = makeHost({ rows: 12, cols: 8 });
  host.act((d) => {
    const [file] = d.luckysheetfile;
    file.dataVerification = Object.fromEntries(
      (validation ?? []).map((key) => [key, { type: "checkbox" }])
    );
    file.luckysheet_conditionformat_save = (ranges ?? []).map(rule);
    prepare?.(file);
  });
  expectUndoRedo(host, () => host.act((d) => insertCells(d, range, direction)));
  return sheetOf(host.ctx);
}

test("validation of blank cells ends at the edge of the sheet", () => {
  const down = shifted({
    validation: ["9_1", "10_1", "11_1", "11_2"],
    range: { row: [2, 3], column: [1, 1] },
    direction: "down",
  });
  expect(Object.keys(down.dataVerification)).toEqual(["11_1", "11_2"]);
  expect(down.data).toHaveLength(12);
  const right = shifted({
    validation: ["1_6", "1_7", "2_7"],
    range: { row: [1, 1], column: [0, 0] },
    direction: "right",
  });
  expect(Object.keys(right.dataVerification)).toEqual(["1_7", "2_7"]);
});

test("so do conditional formats, but for those of whole columns", () => {
  const { luckysheet_conditionformat_save: rules } = shifted({
    ranges: [
      { row: [0, 11], column: [1, 1] },
      { row: [11, 11], column: [1, 1] },
      { row: [0, 1048575], column: [1, 1] },
    ],
    range: { row: [2, 2], column: [1, 1] },
    direction: "down",
  });
  expect(rules.map(({ cellrange }) => cellrange)).toEqual([
    [{ row: [0, 11], column: [1, 1] }],
    [{ row: [0, 1048575], column: [1, 1] }],
  ]);
});

test("a cell with content still makes room", () => {
  const { data, dataVerification, hyperlink } = shifted({
    validation: ["11_1"],
    range: { row: [2, 2], column: [1, 1] },
    direction: "down",
    prepare: (file) => {
      file.data[11][1] = { v: 1, m: "1" };
      file.hyperlink = { "11_1": { linkType: "webpage", linkAddress: "x" } };
    },
  });
  expect(data).toHaveLength(13);
  expect(Object.keys(dataVerification)).toEqual(["12_1"]);
  expect(Object.keys(hyperlink)).toEqual(["12_1"]);
});
