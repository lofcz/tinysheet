import { makeHost } from "../editing/historyHarness";
import { moveCellRange } from "../../src/modules/moveCells";
import { pasteSpecial } from "../../src/modules/pasteSpecial";
import { getBorderInfoCompute } from "../../src/modules/border";

const at = (r, c) => ({ row: [r, r], column: [c, c] });
const line = (borderType, color, range) => ({
  rangeType: "range",
  borderType,
  style: "1",
  color,
  range: [range],
});

function sheet(borderInfo) {
  const host = makeHost({ rows: 12, cols: 8 });
  host.act((d) => {
    d.luckysheetfile[0].config = { borderInfo };
    d.config = d.luckysheetfile[0].config;
  });
  return host;
}

const move = (host, from, to) =>
  host.act((d) => {
    moveCellRange(
      d,
      { sheetId: "id_1", range: from },
      { sheetId: "id_1", row: to.row[0], column: to.column[0] }
    );
  });

const sidesOf = (host, r, c) => {
  const lines = getBorderInfoCompute(host.ctx)[`${r}_${c}`] ?? {};
  return Object.fromEntries(
    Object.entries(lines)
      .filter(([, value]) => value)
      .map(([side, { color }]) => [side, color])
  );
};

// ECMA-376 Part 1, 18.8.4: a border belongs to the format of one cell
test("a moved cell leaves the lines of the cells next to it", () => {
  const host = sheet([
    line("border-left", "#0a0", at(2, 1)),
    line("border-bottom", "#a00", at(1, 1)),
  ]);
  move(host, at(2, 1), at(7, 5));
  expect(sidesOf(host, 7, 5)).toEqual({ l: "#0a0" });
  expect(sidesOf(host, 1, 1)).toEqual({ b: "#a00" });
});

test("a moved cell brings its lines, over those of its new neighbours", () => {
  const host = sheet([
    line("border-top", "#0a0", at(4, 1)),
    line("border-bottom", "#a00", at(1, 5)),
  ]);
  move(host, at(1, 5), at(3, 1));
  expect(sidesOf(host, 3, 1)).toEqual({ b: "#a00" });
  expect(sidesOf(host, 4, 1)).toEqual({ t: "#a00" });
  // the neighbour still has its own line when the cell moves on
  move(host, at(3, 1), at(8, 3));
  expect(sidesOf(host, 4, 1)).toEqual({ t: "#0a0" });
});

test("a copied cell leaves the lines of the cells next to it", () => {
  const host = sheet([
    line("border-left", "#0a0", at(2, 1)),
    line("border-bottom", "#a00", at(1, 1)),
  ]);
  host.act((d) => {
    d.luckysheet_copy_save = {
      dataSheetId: "id_1",
      copyRange: [at(2, 1)],
      RowlChange: false,
      HasMC: false,
    };
    d.luckysheet_select_save = [{ ...at(7, 5), row_focus: 7, column_focus: 5 }];
    expect(pasteSpecial(d)).toBe(true);
  });
  expect(sidesOf(host, 7, 5)).toEqual({ l: "#0a0" });
});

test("a line cleared from the other side does not come back", () => {
  const host = sheet([
    line("border-left", "#0a0", at(2, 2)),
    line("border-bottom", "#00a", at(2, 2)),
    line("border-none", "#000", at(2, 1)),
  ]);
  move(host, at(2, 2), at(7, 5));
  expect(sidesOf(host, 7, 5)).toEqual({ b: "#00a" });
});
