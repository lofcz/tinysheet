// Panes, selection, headings and zoom of a sheet, as Excel stores them.
import test from "node:test";
import assert from "node:assert/strict";
import { exportToXlsx } from "../dist/index.js";
import { importXlsx, patchZip, zipText } from "./helpers.mjs";

const SHEET1 = "xl/worksheets/sheet1.xml";
const sheet = (extra) => ({
  name: "S",
  celldata: [{ r: 0, c: 0, v: { v: "x", m: "x" } }],
  config: {},
  ...extra,
});
const view = (xml) => /<sheetViews>.*<\/sheetViews>/s.exec(xml)[0];

async function roundTrip(extra) {
  const bytes = await exportToXlsx([sheet(extra)]);
  return {
    xml: view(await zipText(bytes, SHEET1)),
    back: (await importXlsx(bytes)).sheets[0],
  };
}

test("the selection is kept without frozen panes", async () => {
  const { xml, back } = await roundTrip({
    luckysheet_select_save: [
      { row: [1, 2], column: [0, 1], row_focus: 1, column_focus: 0 },
      { row: [4, 6], column: [2, 3], row_focus: 5, column_focus: 3 },
    ],
  });
  assert.match(
    xml,
    /<selection activeCell="D6" activeCellId="1" sqref="A2:B3 C5:D7"\/>/
  );
  assert.deepEqual(back.luckysheet_select_save, [
    { row: [1, 2], column: [0, 1] },
    { row: [4, 6], column: [2, 3], row_focus: 5, column_focus: 3 },
  ]);
});

test("rows frozen in a scrolled window keep their count and place", async () => {
  // rows 11-13 are shown above the line, the first ten are scrolled away
  const frozen = {
    type: "rangeRow",
    range: { row_focus: 12, column_focus: 0 },
    top: 10,
    left: 0,
  };
  const { xml, back } = await roundTrip({ frozen });
  assert.match(xml, /<sheetView [^>]*topLeftCell="A11"/);
  assert.match(
    xml,
    /<pane ySplit="3" topLeftCell="A14" activePane="bottomLeft" state="frozen"\/>/
  );
  assert.deepEqual(back.frozen, frozen);
});

test("split panes stay split", async () => {
  const frozen = {
    type: "rangeBoth",
    range: { row_focus: 3, column_focus: 1 },
    top: 0,
    left: 0,
    split: true,
  };
  const { xml, back } = await roundTrip({
    frozen,
    defaultRowHeight: 20,
    config: { rowlen: { 1: 40 }, columnlen: { 0: 71 }, colhidden: { 2: 0 } },
    luckysheet_select_save: [{ row: [5, 5], column: [4, 4] }],
  });
  // rows of 15 + 30 + 15 + 15 pt and Excel's 15 pt of column headings
  assert.match(xml, /ySplit="1800"/);
  // columns of 64 and 65 px and Excel's 19.5 pt of row headings
  assert.match(xml, /xSplit="2325"/);
  assert.match(xml, /topLeftCell="C5" activePane="bottomRight"\/>/);
  assert.match(xml, /<selection pane="bottomRight" activeCell="E6"/);
  assert.deepEqual(back.frozen, frozen);
});

test("a preserved workbook keeps its view until it is changed", async () => {
  const source = await patchZip(await exportToXlsx([sheet()]), {
    [SHEET1]: (xml) =>
      xml.replace(
        /<sheetViews>.*<\/sheetViews>/s,
        '<sheetViews><sheetView tabSelected="1" view="pageBreakPreview" zoomScale="60" zoomScaleNormal="100" workbookViewId="0"><pane xSplit="2325" topLeftCell="C1"/><selection activeCell="B2" sqref="B2:C3"/></sheetView></sheetViews>'
      ),
  });
  const imported = await importXlsx(source);
  assert.equal(imported.sheets[0].frozen.split, true);
  const save = async (sheets) =>
    view(
      await zipText(
        await exportToXlsx(sheets, { preservation: imported.preservation }),
        SHEET1
      )
    );
  const kept = await save(imported.sheets);
  assert.match(kept, /view="pageBreakPreview" zoomScale="60"/);
  assert.match(kept, /<pane xSplit="2325" topLeftCell="C1"\/>/);
  const changed = await save([
    { ...imported.sheets[0], frozen: undefined, showRowColHeaders: false },
  ]);
  assert.doesNotMatch(changed, /<pane/);
  assert.match(changed, /showRowColHeaders="0"/);
});
