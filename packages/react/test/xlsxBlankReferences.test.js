import JSZip from "jszip";
import { Workbook, writeXlsx } from "@lofcz/ts-xlsx";
import {
  calculateNow,
  FormulaCache,
  isCalculationPending,
  resolveChartModel,
} from "@lofcz/tinysheet-core";
import { parseExcel } from "../../excel/src/parse/parseExcel";
import { applyExcelImportHydration } from "../../excel/src/hydrate/applyExcelImportHydration";
import { contextFactory } from "../../core/test/factories/context";
import { input } from "../../core/test/formula/helpers";

// Excel's values. A1:A3 and Other!A1 are blank, B1:B3 are =A1, =A2 and =A3.
const RESULTS = {
  "COUNTA(B1:B3)": 3,
  "COUNTA(A1:A3)": 0,
  "COUNT(B1:B3)": 3,
  "COUNTBLANK(A1:B3)": 3,
  "ISBLANK(B1)": false,
  "ISBLANK(A1)": true,
  "ISNUMBER(B1)": true,
  'B1&"x"': "0x",
  'A1&"x"': "x",
  'B1=""': false,
  'A1=""': true,
  "A1=0": true,
  "AVERAGE(B1:B3)": 0,
  "COUNTIF(B1:B3,0)": 3,
  "Other!A1": 0,
  "VLOOKUP(1,E1:F1,2,FALSE)": 0,
  'IF(A1="",A1,1)': 0,
  "TYPE(B1)": 1,
  "LEN(B1)": 1,
};
const FORMULAS = Object.keys(RESULTS);

/** The workbook with `saved` in place of the values Excel had stored. */
async function file(saved, calcPr) {
  const workbook = new Workbook();
  const sheet = workbook.addWorksheet("Main");
  workbook.addWorksheet("Other").getCell("B2").value = 1;
  sheet.getCell("E1").value = 1;
  [1, 2, 3].forEach((r) => {
    sheet.getCell(`B${r}`).value = { formula: `A${r}`, result: 0 };
  });
  FORMULAS.forEach((formula, i) => {
    sheet.getCell(`C${i + 1}`).value = { formula, result: 0 };
  });
  const zip = await JSZip.loadAsync(writeXlsx(workbook));
  const path = "xl/worksheets/sheet1.xml";
  const xml = await zip.file(path).async("string");
  const patched = xml.replace(/<\/f><v>0<\/v>/g, `</f>${saved}`);
  expect(patched.split(`</f>${saved}`).length).toBe(FORMULAS.length + 4);
  zip.file(path, patched);
  if (calcPr) {
    const book = await zip.file("xl/workbook.xml").async("string");
    zip.file(
      "xl/workbook.xml",
      book
        .replace(/<calcPr[^>]*>/, "")
        .replace("</workbook>", `${calcPr}</workbook>`)
    );
  }
  return zip.generateAsync({ type: "nodebuffer" });
}

async function open(saved, calcPr) {
  const bytes = await file(saved, calcPr);
  const result = await parseExcel(
    { arrayBuffer: async () => new Uint8Array(bytes).buffer },
    "blank.xlsx"
  );
  const main = result.sheets[0];
  const ctx = contextFactory({
    formulaCache: new FormulaCache(),
    groupValuesRefreshData: [],
    currentSheetId: main.id,
    calculateSheetId: main.id,
    luckysheetfile: result.sheets,
    config: main.config ?? {},
    defaultrowNum: 30,
    defaultcolumnNum: 10,
  });
  applyExcelImportHydration(ctx, result);
  return ctx;
}

const at = (ctx, r, c) => ctx.luckysheetfile[0].data[r][c];
const results = (ctx) =>
  Object.fromEntries(FORMULAS.map((formula, i) => [formula, at(ctx, i, 2)?.v]));
const column = (ctx) =>
  [0, 1, 2].map((r) => [at(ctx, r, 1).v, at(ctx, r, 1).m]);
const ZEROS = [
  [0, "0"],
  [0, "0"],
  [0, "0"],
];

describe.each([
  ["a saved 0", "<v>0</v>"],
  ["no saved value", ""],
  ["an empty saved value", "<v></v>"],
])("a reference to a blank cell with %s", (_what, saved) => {
  test("is 0 after the import, an edit and F9", async () => {
    const ctx = await open(saved);
    expect(column(ctx)).toEqual(ZEROS);
    expect(results(ctx)).toEqual(RESULTS);
    input(ctx, "A1", "7", ctx.currentSheetId);
    expect(at(ctx, 0, 1).v).toBe(7);
    input(ctx, "A1", "", ctx.currentSheetId);
    expect(column(ctx)).toEqual(ZEROS);
    expect(results(ctx)).toEqual(RESULTS);
    calculateNow(ctx);
    expect(results(ctx)).toEqual(RESULTS);
  });
});

test("a chart plots the 0 of the formula and leaves the blank cell out", async () => {
  const ctx = await open("");
  const { id } = ctx.luckysheetfile[0];
  const series = (column) => ({
    id: `s${column}`,
    values: { sheetId: id, row: [0, 2], column: [column, column] },
  });
  const plotted = () =>
    resolveChartModel(ctx, {
      id: "chart",
      type: "line",
      series: [series(1), series(0)],
    }).series.map(({ values }) => values);
  expect(plotted()).toEqual([
    [0, 0, 0],
    [null, null, null],
  ]);
  input(ctx, "A2", "4", id);
  expect(plotted()).toEqual([
    [0, 4, 0],
    [null, 4, null],
  ]);
});

test("with manual calculation it follows at F9", async () => {
  const ctx = await open("<v>0</v>", '<calcPr calcMode="manual"/>');
  expect(column(ctx)).toEqual(ZEROS);
  input(ctx, "A1", "7", ctx.currentSheetId);
  expect(at(ctx, 0, 1).v).toBe(0);
  expect(isCalculationPending(ctx)).toBe(true);
  calculateNow(ctx);
  expect(at(ctx, 0, 1).v).toBe(7);
  input(ctx, "A1", "", ctx.currentSheetId);
  calculateNow(ctx);
  expect(column(ctx)).toEqual(ZEROS);
  expect(results(ctx)).toEqual(RESULTS);
});
