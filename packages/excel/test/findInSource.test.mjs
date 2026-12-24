// Find reads the texts of an imported sheet without decoding its cells.
import test from "node:test";
import assert from "node:assert/strict";
import { Workbook, writeXlsx } from "@lofcz/ts-xlsx";
import {
  expandCellData,
  findAllMatches,
  getSourceMatrixStats,
} from "@lofcz/tinysheet-core";
import { parseExcel } from "../dist/index.js";

const VALUES = [
  "plain x",
  "a & b < c x",
  "line x\nbreak",
  " spaced x ",
  "_x0041_x",
  "",
  12.5,
  true,
  new Date(Date.UTC(2024, 0, 5)),
  { formula: 'A1&"x"', result: "plain xx" },
  { richText: [{ text: "rich ", font: { bold: true } }, { text: "x" }] },
  null,
];

function workbookBytes(useSharedStrings) {
  const wb = new Workbook();
  const ws = wb.addWorksheet("Data");
  VALUES.forEach((value, i) => {
    ws.getCell(`A${i + 1}`).value = value;
    ws.getCell(`B${i + 1}`).value = value;
    ws.getCell(`B${i + 1}`).font = { bold: true };
  });
  ws.getCell("D1").value = "merged x";
  ws.mergeCells("D1:E2");
  return writeXlsx(wb, { useSharedStrings });
}

for (const shared of [false, true])
  test(`Find sees the same in a source as in its cells (${shared ? "shared" : "inline"} strings)`, async () => {
    const bytes = workbookBytes(shared);
    const find = (sheet, text, lookIn) =>
      findAllMatches(
        { currentSheetId: sheet.id, luckysheetfile: [sheet] },
        text,
        { lookIn }
      );
    const { sheets } = await parseExcel(bytes);
    const plain = (await parseExcel(bytes)).sheets[0];
    const cells = { ...plain, celldata: plain.celldata };
    cells.data = expandCellData(cells);
    for (const lookIn of ["formulas", "values"])
      for (const text of ["x", "*", "&", "A", "1", "TRUE", "break", "_"]) {
        const expected = find(cells, text, lookIn);
        assert.ok(expected.length > 0 || text === "_", text);
        assert.deepEqual(find(sheets[0], text, lookIn), expected, text);
      }
  });

test("a search without matches decodes no text cells", async () => {
  const wb = new Workbook();
  const ws = wb.addWorksheet("Data");
  for (let r = 1; r <= 500; r += 1) ws.getCell(`A${r}`).value = `Text ${r}`;
  const { sheets } = await parseExcel(writeXlsx(wb));
  const ctx = { currentSheetId: sheets[0].id, luckysheetfile: sheets };
  const before = getSourceMatrixStats(sheets[0].data).decodedCells;
  assert.equal(findAllMatches(ctx, "nowhere").length, 0);
  assert.equal(getSourceMatrixStats(sheets[0].data).decodedCells, before);
  assert.equal(findAllMatches(ctx, "text 50").length, 2);
});
