/**
 * What a calculation leaves in the cells is what calculating everything again
 * gives, whatever order the formulas were found in.
 */
import { cellAt, makeHost, type, val } from "../editing/historyHarness";
import { updateCell } from "../../src/modules/cell";
import { applyFilterCondition, createFilter } from "../../src/modules/filter";
import { fillSelectionFromEdge } from "../../src/modules/dropCell";
import {
  getCircularReferences,
  runRecalcSlice,
} from "../../src/modules/formulaHelper";
import { mergeCells } from "../../src/modules/merge";
import { recalculateWorkbook } from "../../src/modules/names";
import {
  getRecalcBudget,
  hasPendingRecalc,
  setRecalcBudget,
  setRecalcScheduler,
} from "../../src/modules/recalcScheduler";
import { deleteRowCol, insertRowCol } from "../../src/modules/rowcol";
import { replaceNextMatch } from "../../src/modules/searchReplace";
import {
  clearGroupedSheetsContents,
  mirrorGroupedSheetEdits,
  toggleSheetInGroup,
} from "../../src/modules/sheet";
import { deleteCells } from "../../src/modules/shiftCells";

const id = "id_1";
const enter = (d, r, c, text) =>
  updateCell(d, r, c, { innerText: text, innerHTML: text }, text);

const values = (ctx) =>
  ctx.luckysheetfile.map((sheet) =>
    sheet.data.map((row) => row.map((cell) => cell?.v ?? null))
  );

/** The values are those of a full calculation. */
function expectSettled(host) {
  const before = values(host.ctx);
  host.act((d) => recalculateWorkbook(d), { noHistory: true });
  expect(before).toEqual(values(host.ctx));
}

describe("references found while calculating", () => {
  test.each([
    ["INDIRECT", '=INDIRECT("D4")*2'],
    ["OFFSET", "=OFFSET(D1,3,0)*2"],
  ])("%s reads a formula calculated after it", (_name, formula) => {
    const host = makeHost();
    type(host, "D5", "=ROWS(A1:A5)*10");
    type(host, "F9", formula);
    type(host, "G9", "=F9+1");
    host.act((d) => deleteRowCol(d, { type: "row", start: 1, end: 1, id }));
    expect(val(host.ctx, "D4")).toBe(40);
    expect(val(host.ctx, "F8")).toBe(80);
    expect(val(host.ctx, "G8")).toBe(81);
    expectSettled(host);
  });

  test("one that reads another one, and what depends on both", () => {
    const host = makeHost();
    type(host, "A1", "5");
    type(host, "C1", "=A1+ROWS(D1:D6)");
    type(host, "A8", '=INDIRECT("C1")+1');
    type(host, "A7", '=INDIRECT("A9")+1');
    type(host, "B8", "=A7+A8");
    host.act((d) =>
      insertRowCol(d, {
        type: "row",
        index: 5,
        count: 1,
        direction: "lefttop",
        id,
      })
    );
    expect(["A8", "A9", "B9"].map((a1) => val(host.ctx, a1))).toEqual([
      14, 13, 27,
    ]);
    type(host, "A1", "50");
    expect(["A8", "A9", "B9"].map((a1) => val(host.ctx, a1))).toEqual([
      59, 58, 117,
    ]);
  });

  test("references that change on a cycle come to an end", () => {
    const host = makeHost();
    type(host, "A1", '=INDIRECT(IF(B1=1,"C1","B1"))+1');
    type(host, "B1", '=INDIRECT(IF(A1=1,"A1","C1"))+1');
    host.act((d) => recalculateWorkbook(d));
    expect(typeof val(host.ctx, "A1")).toBe("number");
  });

  test("a calculation in slices", () => {
    const budget = getRecalcBudget();
    const host = makeHost({ rows: 105, cols: 4 });
    type(host, "A1", "=ROWS(D1:D5)");
    for (let r = 2; r <= 100; r += 1) type(host, `A${r}`, `=A${r - 1}+1`);
    type(host, "B50", '=INDIRECT("A101")');
    type(host, "B51", "=B50*2");
    setRecalcScheduler(host.ctx, () => {});
    setRecalcBudget(0.0001);
    try {
      host.act((d) =>
        insertRowCol(d, {
          type: "row",
          index: 2,
          count: 1,
          direction: "lefttop",
          id,
        })
      );
      expect(hasPendingRecalc(host.ctx)).toBe(true);
      while (hasPendingRecalc(host.ctx)) {
        host.act((d) => runRecalcSlice(d), { noHistory: true });
      }
    } finally {
      setRecalcBudget(budget);
      setRecalcScheduler(host.ctx, null);
    }
    expect(val(host.ctx, "A101")).toBe(105);
    expect(["B51", "B52"].map((a1) => val(host.ctx, a1))).toEqual([105, 210]);
  });
});

describe("spilled values", () => {
  test("a sum follows an array whose formula is deleted with its cells", () => {
    const host = makeHost();
    type(host, "C2", "=COUNTA(D5:E6)");
    type(host, "D3", "=TRANSPOSE(D6:F7)");
    expect(val(host.ctx, "C2")).toBe(2);
    host.act((d) => deleteCells(d, { row: [1, 3], column: [3, 5] }, "left"));
    expect(val(host.ctx, "C2")).toBe(0);
  });

  test("a formula follows an array that it kept from spilling", () => {
    const host = makeHost();
    type(host, "D1", "1");
    type(host, "D2", "2");
    type(host, "F6", "=AVERAGE(5:5)");
    type(host, "F5", "=UNIQUE(D1:D2)");
    expect(val(host.ctx, "F6")).toBe("#SPILL!");
    host.act((d) => deleteRowCol(d, { type: "column", start: 3, end: 3, id }));
    expect(val(host.ctx, "E5")).toBe("#REF!");
    expect(val(host.ctx, "E6")).toBe("#REF!");
  });

  test("the sheet grows for an array and for one that reads it", () => {
    const host = makeHost({ rows: 10, cols: 6 });
    type(host, "E10", '=FILTER(F6:F8,F6:F8<>"",0)');
    type(host, "E5", "=SEQUENCE(4,3)");
    expect(["E5", "G8"].map((a1) => val(host.ctx, a1))).toEqual([1, 12]);
    expect(["E10", "E11", "E12"].map((a1) => val(host.ctx, a1))).toEqual([
      5, 8, 11,
    ]);
    expectSettled(host);
  });

  test("merging over an array reaches what read its values", () => {
    const host = makeHost();
    type(host, "G7", '=IF(F3="",1,2)');
    type(host, "D3", "=SEQUENCE(1,3)");
    expect(val(host.ctx, "G7")).toBe(2);
    host.act((d) =>
      mergeCells(d, id, [{ row: [2, 2], column: [4, 5] }], "merge-all")
    );
    expect(val(host.ctx, "D3")).toBe("#SPILL!");
    expect(val(host.ctx, "G7")).toBe(1);
  });
});

test("merging reaches what reads an array over the merged cells", () => {
  const host = makeHost();
  type(host, "G5", "kept");
  type(host, "A8", '=F3:G3&"!"');
  type(host, "D8", "=B8");
  host.act((d) =>
    mergeCells(d, id, [{ row: [2, 4], column: [6, 6] }], "merge-all")
  );
  expect(val(host.ctx, "B8")).toBe("kept!");
  expect(val(host.ctx, "D8")).toBe("kept!");
});

test.each([
  ["clearing", (d) => clearGroupedSheetsContents(d), "!"],
  ["entering", (d) => enter(d, 2, 6, "new"), "new!"],
])("%s in grouped sheets reaches what reads an array", (_what, edit, shown) => {
  const host = makeHost();
  type(host, "G3", "old", "id_2");
  type(host, "A8", '=F3:G3&"!"', "id_2");
  type(host, "D8", "=B8", "id_2");
  host.act(
    (d) => {
      d.luckysheet_select_save = [{ row: [2, 2], column: [6, 6] }];
      toggleSheetInGroup(d, "id_2");
    },
    { noHistory: true }
  );
  const base = host.ctx;
  host.act((d) => {
    edit(d);
    mirrorGroupedSheetEdits(base, d);
  });
  expect(val(host.ctx, "B8", "id_2")).toBe(shown);
  expect(val(host.ctx, "D8", "id_2")).toBe(shown);
});

test("replacing in formatted text reaches what reads an array", () => {
  const host = makeHost();
  type(host, "A8", '=F3:G3&"!"');
  type(host, "D8", "=B8");
  host.act((d) => {
    d.luckysheetfile[0].data[2][6] = {
      ct: { fa: "General", t: "inlineStr", s: [{ v: "old", bl: 1 }] },
    };
    recalculateWorkbook(d);
  });
  expect(val(host.ctx, "D8")).toBe("old!");
  host.act((d) => {
    d.luckysheet_select_save = [
      { row: [2, 2], column: [6, 6], row_focus: 2, column_focus: 6 },
    ];
    replaceNextMatch(d, "old", "new");
  });
  expect(val(host.ctx, "D8")).toBe("new!");
});

test("SUBTOTAL leaves out the rows that are hidden after rows are deleted", () => {
  const host = makeHost();
  ["n", "1", "2", "9", "3"].forEach((v, r) => type(host, `D${r + 1}`, v));
  type(host, "A8", "5");
  type(host, "C1", "=SUBTOTAL(109,A7:A8)");
  host.act((d) => {
    d.luckysheet_select_save = [{ row: [0, 4], column: [3, 3] }];
    createFilter(d);
    applyFilterCondition(d, 3, {
      type: "custom",
      op1: "greaterThan",
      value1: "8",
    });
  });
  host.act((d) => deleteRowCol(d, { type: "row", start: 4, end: 6, id }));
  expect(cellAt(host.ctx, "C1").f).toBe("=SUBTOTAL(109,A5:A5)");
  expect(val(host.ctx, "C1")).toBe(5);
});

test("a formula that blocks the array it reads shows #SPILL!, too", () => {
  const host = makeHost();
  type(host, "A6", "=SEQUENCE(2)");
  type(host, "C7", "=A7");
  type(host, "A7", '=IF(A6="",1,A6+1)');
  expect(["A6", "A7", "C7"].map((a1) => val(host.ctx, a1))).toEqual([
    "#SPILL!",
    "#SPILL!",
    "#SPILL!",
  ]);
  expect(getCircularReferences(host.ctx)).toEqual([]);
  expectSettled(host);
  type(host, "A7", "");
  expect(["A6", "A7", "C7"].map((a1) => val(host.ctx, a1))).toEqual([1, 2, 2]);
});

test("a command reads the results of the one before in the same update", () => {
  const host = makeHost();
  type(host, "A1", "1");
  type(host, "C1", "=A1*2");
  type(host, "D1", "5");
  type(host, "E1", "=C1+D2");
  host.act((d) => {
    enter(d, 0, 0, "10");
    d.luckysheet_select_save = [{ row: [0, 1], column: [3, 3] }];
    fillSelectionFromEdge(d, "down");
  });
  expect(val(host.ctx, "E1")).toBe(25);
});
