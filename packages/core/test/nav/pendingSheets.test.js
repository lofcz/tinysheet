import { makeHost } from "../editing/historyHarness";
import { goToReference } from "../../src/modules/goTo";
import {
  findAllMatches,
  findNextMatch,
  replaceAllMatches,
} from "../../src/modules/searchReplace";
import { selectRangesOnSheet } from "../../src/modules/goTo";

const WORKBOOK = { scope: "workbook" };

/** Sheet2 was not shown yet: its cells are in `celldata` only. */
function book() {
  const host = makeHost();
  const [first, second] = host.ctx.luckysheetfile;
  const { data: _data, ...rest } = second;
  const v = { v: "find me", m: "find me", ct: { fa: "General", t: "g" } };
  const pending = {
    ...rest,
    row: 12,
    column: 8,
    celldata: [{ r: 2, c: 1, v }],
  };
  host.ctx = {
    ...host.ctx,
    defaultrowNum: 12,
    defaultcolumnNum: 8,
    luckysheetfile: [first, pending],
  };
  return host;
}
const shown = ({ ctx }) => [
  ctx.currentSheetId,
  ctx.luckysheet_select_save[0].row[0],
  ctx.luckysheet_select_save[0].column[0],
];

test("cells of a sheet not shown yet are found", () => {
  const host = book();
  expect(findAllMatches(host.ctx, "find", WORKBOOK)).toMatchObject([
    { sheetId: "id_2", r: 2, c: 1 },
  ]);
  host.act((d) => findNextMatch(d, "find", WORKBOOK));
  expect(shown(host)).toEqual(["id_2", 2, 1]);
  expect(host.ctx.luckysheetfile[1].data[2][1].v).toBe("find me");
});

test("and replaced", () => {
  const host = book();
  let count;
  host.act((d) => {
    count = replaceAllMatches(d, "find", "keep", WORKBOOK);
  });
  expect(count).toBe(1);
  expect(host.ctx.luckysheetfile[1].data[2][1].v).toBe("keep me");
  expect(host.ctx.luckysheetfile[1].celldata).toBeUndefined();
});

test("Go To shows it", () => {
  const host = book();
  let done;
  host.act((d) => {
    done = goToReference(d, "Sheet2!B3");
  });
  expect(done).toBe(true);
  expect(shown(host)).toEqual(["id_2", 2, 1]);
});

test("a range past the end of the sheet is not selected", () => {
  const { ctx } = makeHost();
  const range = { row: [50, 50], column: [0, 0] };
  expect(selectRangesOnSheet(ctx, "id_1", [range])).toBe(false);
  expect(ctx.luckysheet_select_save[0].row).toEqual([0, 0]);
});
