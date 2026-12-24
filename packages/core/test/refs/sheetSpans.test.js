import { contextFactory } from "../factories/context";
import { FormulaCache } from "../../src";
import { groupValuesRefresh } from "../../src/modules/formula";
import { cell, input, value as shown } from "../formula/helpers";
import { setSheetOrder, setSheetName } from "../../src/api/workbook";
import {
  addSheet,
  deleteSheet,
  duplicateSheet,
  hideSheets,
  moveSheet,
} from "../../src/modules/sheet";
import {
  createSheetLookup,
  offsetFormula,
  rewriteFormula,
} from "../../src/modules/refAdjust";
import {
  getNameDependencies,
  normalizeRefersTo,
  saveDefinedName,
} from "../../src/modules/names";
import { insertRowCol, deleteRowCol } from "../../src/modules/rowcol";
import {
  cycleReference,
  formulaTextToHTML,
  parseReference,
  tokenizeFormula,
} from "../../src/modules/formulaEditor";
import {
  createFormulaEvaluation,
  evaluateNextStep,
  getEvaluationView,
} from "../../src/modules/evaluateFormula";

// Microsoft, "Create a 3-D reference to the same cell range on multiple
// worksheets": which sheets belong to the reference, and what moving,
// copying, inserting and deleting sheets does to it.

const NAMES = ["Total", "Jan", "Feb 2026", "It's", "Apr", "Rest"];

function book({ order, pending } = {}) {
  const ctx = contextFactory({
    formulaCache: new FormulaCache(),
    groupValuesRefreshData: [],
    currentSheetId: "s0",
    defaultrowNum: 8,
    defaultcolumnNum: 5,
    luckysheetfile: NAMES.map((name, i) => {
      const data = Array.from({ length: 8 }, () => Array(5).fill(null));
      const cells = [
        [0, 0, 10 ** (i - 1)],
        [1, 1, i],
      ];
      if (i > 0) {
        cells.forEach(([r, c, v]) => {
          data[r][c] = { v, m: String(v), ct: { fa: "General", t: "n" } };
        });
      }
      const sheet = { name, id: `s${i}`, order: order?.[i] ?? i };
      return pending && i > 0
        ? {
            ...sheet,
            row: 8,
            column: 5,
            celldata: cells.map(([r, c]) => ({ r, c, v: data[r][c] })),
          }
        : { ...sheet, data };
    }),
  });
  return ctx;
}
const value = (ctx, a1, sheetId) => {
  groupValuesRefresh(ctx);
  return shown(ctx, a1, sheetId);
};
const formula = (ctx, a1 = "A1") => cell(ctx, a1, "s0").f;
// Jan 1, Feb 10, It's 100, Apr 1000, Rest 10000
const SPAN = "=SUM(Jan:Apr!A1)";

describe("the sheets of a 3-D reference", () => {
  test("all from the first to the second in tab order, hidden included", () => {
    const ctx = book();
    hideSheets(ctx, ["s2"]);
    input(ctx, "A1", SPAN, "s0");
    input(ctx, "A2", "=SUM(Apr:Jan!A1)", "s0");
    input(ctx, "A3", "=SUM('Feb 2026:It''s'!A1:B2)", "s0");
    input(ctx, "A4", "=COUNT(Jan:Rest!A:A)", "s0");
    input(ctx, "A5", "=SUM(jan:APR!$1:$1)", "s0");
    expect(
      ["A1", "A2", "A3", "A4", "A5"].map((a) => value(ctx, a, "s0"))
    ).toEqual([1111, 1111, 115, 5, 1111]);
  });

  test("the order of the tabs counts, not the order of the file", () => {
    // tabs: Jan, Apr, Rest, Feb 2026, It's, Total
    const ctx = book({ order: [5, 0, 3, 4, 1, 2] });
    input(ctx, "A1", "=SUM(Jan:Rest!A1)", "s0");
    expect(value(ctx, "A1", "s0")).toBe(11001);
  });

  test("an error elsewhere, or when a sheet does not exist", () => {
    const ctx = book();
    input(ctx, "A1", "=Jan:Apr!A1", "s0");
    input(ctx, "A2", '=COUNTIF(Jan:Apr!A1,">0")', "s0");
    input(ctx, "A3", "=SUM(Jan:May!A1)", "s0");
    input(ctx, "A4", '=SUM(INDIRECT("Jan:Apr!A1"))', "s0");
    expect(["A1", "A2", "A3", "A4"].map((a) => value(ctx, a, "s0"))).toEqual([
      "#REF!",
      "#VALUE!",
      "#REF!",
      "#REF!",
    ]);
  });

  test("SHEETS counts them", () => {
    const ctx = book();
    input(ctx, "A1", "=SHEETS(Jan:Apr!A1)", "s0");
    expect(value(ctx, "A1", "s0")).toBe(4);
  });

  test("a chart sheet between them has no cells", () => {
    const ctx = book();
    ctx.luckysheetfile[3].chartSheet = true;
    input(ctx, "A1", SPAN, "s0");
    expect(value(ctx, "A1", "s0")).toBe(1011);
  });
});

describe("recalculation", () => {
  test("a change on any of the sheets", () => {
    const ctx = book();
    input(ctx, "A1", SPAN, "s0");
    input(ctx, "B1", "=A1*2", "s0");
    input(ctx, "A1", "500", "s3");
    expect(value(ctx, "A1", "s0")).toBe(1511);
    expect(value(ctx, "B1", "s0")).toBe(3022);
    input(ctx, "A1", "=Total!C1+1", "s2");
    expect(value(ctx, "A1", "s0")).toBe(1502);
    input(ctx, "C1", "7", "s0");
    expect(value(ctx, "A1", "s0")).toBe(1509);
    input(ctx, "A1", "0", "s5");
    expect(value(ctx, "A1", "s0")).toBe(1509);
  });

  test("a circular reference through one of the sheets", () => {
    const ctx = book();
    input(ctx, "A1", "=SUM(Total:Apr!A1)", "s0");
    input(ctx, "D1", "=SUM(D1,Jan!A1,'Feb 2026'!A1,'It''s'!A1,Apr!A1)", "s0");
    expect(value(ctx, "A1", "s0")).toBe(value(ctx, "D1", "s0"));
  });

  test("sheets that were not opened yet", () => {
    const ctx = book({ pending: true });
    input(ctx, "A1", SPAN, "s0");
    expect(value(ctx, "A1", "s0")).toBe(1111);
  });
});

describe("moving, inserting, copying and deleting sheets", () => {
  const span = (text = SPAN) => {
    const ctx = book();
    input(ctx, "A1", text, "s0");
    return ctx;
  };
  const result = (ctx) => [formula(ctx), value(ctx, "A1", "s0")];

  test("a sheet moved between the ends is included, one moved out is not", () => {
    const ctx = span();
    moveSheet(ctx, "s5", "s2");
    expect(result(ctx)).toEqual([SPAN, 11111]);
    moveSheet(ctx, "s2", "s0");
    expect(result(ctx)).toEqual([SPAN, 11101]);
  });

  test("an end that moves takes in the sheets now between", () => {
    const ctx = span();
    moveSheet(ctx, "s4", null);
    expect(result(ctx)).toEqual([SPAN, 11111]);
  });

  test("ends that change places: the moved one gives way to its neighbour", () => {
    let ctx = span();
    moveSheet(ctx, "s1", null);
    expect(result(ctx)).toEqual(["=SUM('Feb 2026:Apr'!A1)", 1110]);
    ctx = span();
    moveSheet(ctx, "s4", "s0");
    expect(result(ctx)).toEqual(["=SUM('Jan:It''s'!A1)", 111]);
    ctx = span("=SUM(Apr:Jan!A1)");
    moveSheet(ctx, "s1", null);
    expect(result(ctx)).toEqual(["=SUM('Apr:Feb 2026'!A1)", 1110]);
    ctx = span();
    setSheetOrder(ctx, { s0: 0, s2: 1, s3: 2, s4: 3, s1: 4, s5: 5 });
    expect(result(ctx)).toEqual(["=SUM('Feb 2026:Apr'!A1)", 1110]);
  });

  test("definitions of names follow too", () => {
    const ctx = book();
    saveDefinedName(ctx, { name: "Months", refersTo: "=Jan:Apr!$A$1" });
    input(ctx, "A1", "=SUM(Months)", "s0");
    expect(value(ctx, "A1", "s0")).toBe(1111);
    moveSheet(ctx, "s1", null);
    expect(value(ctx, "A1", "s0")).toBe(1110);
    deleteSheet(ctx, "s4");
    expect(value(ctx, "A1", "s0")).toBe(110);
    const names = ctx.luckysheetfile.flatMap((s) => s.definedNames ?? []);
    expect(names.map((d) => d.refersTo)).toEqual(["='Feb 2026:It''s'!$A$1"]);
  });

  test("a new sheet and a copy between the ends", () => {
    const ctx = span();
    const id = duplicateSheet(ctx, "s2");
    expect(result(ctx)).toEqual([SPAN, 1121]);
    input(ctx, "A1", "0", id);
    expect(value(ctx, "A1", "s0")).toBe(1111);
    input(ctx, "B1", "=SHEETS()", "s0");
    addSheet(ctx, undefined, "new", false, "New");
    expect(value(ctx, "B1", "s0")).toBe(8);
  });

  test("the copy of a sheet keeps its 3-D references", () => {
    const ctx = book();
    input(ctx, "C1", "=SUM(Jan:Apr!A1)+Jan!A1", "s1");
    const id = duplicateSheet(ctx, "s1");
    expect(cell(ctx, "C1", id).f).toBe("=SUM(Jan:Apr!A1)+'Jan (2)'!A1");
  });

  test("a deleted end gives way to its neighbour, the last one is #REF!", () => {
    const ctx = span();
    deleteSheet(ctx, "s1");
    expect(result(ctx)).toEqual(["=SUM('Feb 2026:Apr'!A1)", 1110]);
    deleteSheet(ctx, "s3");
    expect(result(ctx)).toEqual(["=SUM('Feb 2026:Apr'!A1)", 1010]);
    deleteSheet(ctx, "s4");
    expect(result(ctx)).toEqual(["=SUM('Feb 2026'!A1)", 10]);
    deleteSheet(ctx, "s2");
    expect(result(ctx)).toEqual(["=SUM(#REF!)", "#REF!"]);
  });

  test("renaming an end", () => {
    const ctx = span();
    setSheetName(ctx, "O'Neil", { id: "s4" });
    expect(formula(ctx)).toBe("=SUM('Jan:O''Neil'!A1)");
    setSheetName(ctx, "Dec", { id: "s4" });
    expect(formula(ctx)).toBe("=SUM(Jan:Dec!A1)");
    input(ctx, "A1", "0", "s4");
    expect(value(ctx, "A1", "s0")).toBe(111);
  });
});

describe("cells that move", () => {
  test("rows and columns of one sheet leave the reference alone", () => {
    const ctx = book();
    input(ctx, "A1", "=SUM(Jan:Apr!A1:B2)", "s0");
    insertRowCol(ctx, {
      type: "row",
      index: 0,
      count: 1,
      direction: "lefttop",
      id: "s1",
    });
    expect(formula(ctx)).toBe("=SUM(Jan:Apr!A1:B2)");
    // Jan's B2 (1) left the range
    expect(value(ctx, "A1", "s0")).toBe(1111 + 2 + 3 + 4);
    deleteRowCol(ctx, { type: "column", start: 0, end: 0, id: "s1" });
    expect(formula(ctx)).toBe("=SUM(Jan:Apr!A1:B2)");
    expect(value(ctx, "A1", "s0")).toBe(1110 + 2 + 3 + 4);
  });

  test("copying and filling moves its cells, not its sheets", () => {
    expect(offsetFormula("=SUM(Jan:Mar!A1)", 1, 2)).toBe("=SUM(Jan:Mar!C2)");
    expect(offsetFormula("=SUM('Feb 2026:It''s'!A$1:$B2)", 1, 1)).toBe(
      "=SUM('Feb 2026:It''s'!B$1:$B3)"
    );
    expect(offsetFormula("=SUM(Jan:Mar!A:A,Jan:Mar!1:1)", 1, 1)).toBe(
      "=SUM(Jan:Mar!B:B,Jan:Mar!2:2)"
    );
  });

  test("a range from a defined name to a cell is no 3-D reference", () => {
    const sheets = [
      { id: "a", name: "Data" },
      { id: "b", name: "Other" },
    ];
    const change = {
      type: "renameSheet",
      sheetId: "a",
      oldName: "Data",
      newName: "My data",
    };
    expect(
      rewriteFormula(
        "=SUM(start:Data!B2)",
        change,
        "b",
        createSheetLookup(sheets, change)
      )
    ).toBe("=SUM(start:'My data'!B2)");
  });
});

describe("names", () => {
  test("a name called like one of the sheets is not put in its place", () => {
    const ctx = book();
    saveDefinedName(ctx, { name: "Jan", refersTo: "=Rest!$A$1" });
    saveDefinedName(ctx, { name: "Apr", refersTo: "=Rest!$A$1" });
    input(ctx, "A1", SPAN, "s0");
    input(ctx, "A2", "=Jan", "s0");
    expect(value(ctx, "A1", "s0")).toBe(1111);
    expect(value(ctx, "A2", "s0")).toBe(10000);
  });

  test("dependencies and definitions", () => {
    const ctx = book();
    expect(normalizeRefersTo(ctx, "=Jan:Apr!A1", "s0")).toBe("=Jan:Apr!A1");
    saveDefinedName(ctx, { name: "Months", refersTo: "=Jan:Apr!$A$1" });
    expect(
      getNameDependencies(ctx, "=SUM(Months)", "s0", 0, 0).map((d) => d.sheetId)
    ).toEqual(["s1", "s2", "s3", "s4"]);
    input(ctx, "A1", "=SUM(Months)", "s0");
    input(ctx, "A1", "0", "s3");
    expect(value(ctx, "A1", "s0")).toBe(1011);
  });
});

describe("the formula editor", () => {
  test.each([
    "Jan:Apr!A1",
    "'Feb 2026:It''s'!$B$2:B5",
    "Jan:Apr!A:A",
    "Jan:Apr!$1:$3",
  ])("%s is one reference", (ref) => {
    const refs = tokenizeFormula(`=SUM(${ref},A1)`).filter(
      (t) => t.type === "reference"
    );
    expect(refs.map((t) => t.text)).toEqual([ref, "A1"]);
    expect(formulaTextToHTML(`=SUM(${ref})`).refCount).toBe(1);
    expect(parseReference(ref).sheetName).toMatch(/^(Jan:Apr|Feb 2026:It's)$/);
  });

  test("a range between two cells is not", () => {
    const refs = tokenizeFormula("=SUM(A1:Apr!B2)").filter(
      (t) => t.type === "reference"
    );
    expect(refs.map((t) => t.text)).toEqual(["A1", "Apr!B2"]);
  });

  test("F4 changes its cells", () => {
    expect(cycleReference("Jan:Apr!A1")).toBe("Jan:Apr!$A$1");
  });

  test("Evaluate Formula shows it as written", () => {
    const ctx = book();
    input(ctx, "A1", "=SUM('Feb 2026:It''s'!A1:B2)+1", "s0");
    const session = createFormulaEvaluation(ctx, "s0", 0, 0);
    const text = () =>
      getEvaluationView(ctx, session)
        .levels[0].segments.map((s) => s.text)
        .join("");
    expect(text()).toContain("SUM('Feb 2026:It''s'!A1:B2)+1");
    evaluateNextStep(ctx, session);
    expect(text()).toContain("115+1");
  });
});
