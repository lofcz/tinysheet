import _ from "lodash";
import {
  deletionOf,
  insertionAt,
  lineAfter,
  lineBefore,
  newLines,
  nextLineLeft,
  oneByOne,
  spanAfter,
} from "../../src/modules/lineChanges";
import { makeHost, sheetOf, type } from "../editing/historyHarness";
import {
  deleteRowCol,
  deleteRowsAt,
  insertRowCol,
  insertRowsAt,
} from "../../src/modules/rowcol";
import { mergeCells } from "../../src/modules/merge";
import { createTable } from "../../src/modules/tables";
import { saveDefinedName } from "../../src/modules/names";
import { insertChart } from "../../src/modules/chart";
import { getBorderInfoCompute } from "../../src/modules/border";

const id = "id_1";
const lines = _.range(0, 30);

describe.each([
  ["insert", insertionAt([2, 2, 5, 11, 29])],
  ["insert", insertionAt([4, 4, 4])],
  ["delete", deletionOf([0, 3, 4, 5, 9, 20, 21])],
  ["delete", deletionOf([7, 8])],
])("%s lines %j at once", (kind, lineChange) => {
  const change = { ...lineChange, type: kind };
  const steps = oneByOne(change);

  test("is the same as one after another", () => {
    const after = (line) =>
      steps.reduce((at, one) => (at == null ? at : lineAfter(one, at)), line);
    const span = (range) =>
      steps.reduce((at, one) => at && spanAfter(one, at), range);
    lines.forEach((a) => {
      expect(lineAfter(change, a)).toBe(after(a));
      lines.slice(a).forEach((b) => {
        expect(spanAfter(change, [a, b])).toEqual(span([a, b]));
      });
    });
  });

  test("tells where a line was", () => {
    const added =
      kind === "insert" ? newLines(lineChange).map(({ at }) => at) : [];
    lines.forEach((line) => {
      const at = lineAfter(change, line);
      if (at != null) expect(lineBefore(change, at)).toBe(line);
    });
    added.forEach((line) => expect(lineBefore(change, line)).toBeNull());
  });
});

test("the lines left next to deleted ones", () => {
  const deletion = deletionOf([3, 4, 9]);
  expect([2, 3, 4, 5, 9].map((i) => nextLineLeft(deletion, i, 1))).toEqual([
    2, 5, 5, 5, 10,
  ]);
  expect([2, 3, 4, 5, 9].map((i) => nextLineLeft(deletion, i, -1))).toEqual([
    2, 2, 2, 5, 8,
  ]);
});

/** A sheet with a bit of everything that rows carry along. */
function sheet() {
  const host = makeHost({ rows: 24, cols: 8 });
  host.act((d) => {
    const { data } = d.luckysheetfile[0];
    data.forEach((row, r) => {
      row[0] = { v: r, m: `${r}`, bg: r % 3 ? undefined : "#ff0000" };
    });
    data[6][5] = { v: "note", m: "note", ps: { left: 500, top: 130 } };
  });
  type(host, "H1", "=SUM(A3:A9)");
  type(host, "H12", "=A6&A20");
  type(host, "A1", "=Sheet1!A4+Total", "id_2");
  ["C2", "D2"].forEach((a1) => type(host, a1, a1));
  host.act((d) => {
    createTable(d, id, { row: [1, 9], column: [2, 3] });
    saveDefinedName(d, { name: "Total", refersTo: "=Sheet1!$A$5:$A$15" });
    mergeCells(d, id, [{ row: [3, 6], column: [5, 5] }], "merge-all");
    insertChart(d, {
      type: "column",
      range: { sheetId: id, row: [0, 8], column: [0, 0] },
      left: 400,
      top: 90,
    });
    const file = d.luckysheetfile[0];
    file.tables[0].columns[1].calculatedFormula = "=A3*2";
    file.dataVerification = { "4_1": { type: "checkbox", value1: "1" } };
    file.hyperlink = { "5_0": { linkType: "webpage", linkAddress: "x" } };
    file.luckysheet_conditionformat_save = [
      {
        type: "default",
        cellrange: [{ row: [4, 12], column: [0, 1] }],
        format: { textColor: "#f00" },
        conditionName: "formula",
        conditionRange: [],
        conditionValue: ["=A5>A6"],
      },
    ];
    file.pageSetup = { rowBreaks: [5, 10], printTitleRows: [2, 4] };
    file.frozen = { type: "rangeRow", range: { row_focus: 5 } };
    const config = {
      ...file.config,
      rowlen: { 4: 40, 11: 25 },
      customHeight: { 4: 1 },
      rowhidden: { 13: 0 },
      cellReadOnly: { "15_0": 1 },
      rowOutlineLevel: { 4: 1, 5: 1, 6: 2, 7: 2, 8: 1 },
      borderInfo: [
        {
          rangeType: "range",
          borderType: "border-outside",
          color: "#000",
          style: "1",
          range: [{ row: [4, 11], column: [1, 2] }],
        },
        {
          rangeType: "cell",
          value: { row_index: 4, col_index: 6, b: { color: "#111", style: 1 } },
        },
      ],
    };
    file.config = config;
    d.config = config;
  });
  return host;
}

/** The sheets, with the borders as they are drawn. */
function state({ ctx }) {
  const sheets = JSON.parse(JSON.stringify(ctx.luckysheetfile));
  sheets.forEach((file) => {
    delete file.config.borderInfo;
    file.calcChain = _.sortBy(file.calcChain, ["r", "c"]);
    file.luckysheet_select_save = undefined;
    file.charts?.forEach((chart) => delete chart.id);
  });
  return { sheets, borders: getBorderInfoCompute(ctx) };
}

test("rows inserted at once are the rows inserted one after another", () => {
  const places = [2, 5, 5, 6, 12, 16];
  const [once, each] = [sheet(), sheet()];
  once.act((d) => {
    insertRowsAt(d, places, id);
  });
  each.act((d) => {
    [...places].reverse().forEach((index) =>
      insertRowCol(
        d,
        {
          type: "row",
          index: index - 1,
          count: 1,
          direction: "rightbottom",
          id,
        },
        false
      )
    );
  });
  expect(sheetOf(once.ctx).data).toHaveLength(30);
  expect(state(once)).toEqual(state(each));
});

test("rows deleted at once are the rows deleted one after another", () => {
  const rows = [1, 4, 5, 8, 12, 13, 21];
  const [once, each] = [sheet(), sheet()];
  once.act((d) => {
    deleteRowsAt(d, rows, id);
  });
  each.act((d) => {
    [...rows]
      .reverse()
      .forEach((row) =>
        deleteRowCol(d, { type: "row", start: row, end: row, id })
      );
  });
  expect(sheetOf(once.ctx).data).toHaveLength(17);
  expect(state(once)).toEqual(state(each));
});
