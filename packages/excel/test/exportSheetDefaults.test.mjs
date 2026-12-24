import test from "node:test";
import assert from "node:assert/strict";
import { exportToXlsx } from "../dist/index.js";
import { importXlsx, zipText } from "./helpers.mjs";

const defaultWidth = async (sheet, options) => {
  const bytes = await exportToXlsx(
    [
      {
        name: "S",
        celldata: [{ r: 0, c: 0, v: { v: "x", m: "x" } }],
        ...sheet,
      },
    ],
    options
  );
  return {
    bytes,
    width: Number(
      /defaultColWidth="([^"]*)"/.exec(
        await zipText(bytes, "xl/worksheets/sheet1.xml")
      )[1]
    ),
  };
};

test("a sheet's default column width survives a round trip", async () => {
  // 99 px stand for 88 of Excel's: Truncate(88 / 7 * 256) / 256 characters
  const { bytes, width } = await defaultWidth({ defaultColWidth: 99 });
  assert.equal(width, 12.5703125);
  const [sheet] = (await importXlsx(bytes)).sheets;
  assert.equal(sheet.defaultColWidth, 99);
  // the default is the sheet's, not a width of its columns
  assert.equal(sheet.config.columnlen, undefined);
});

test("the default column width falls back to 73 px, an option wins", async () => {
  const standard = (await defaultWidth({})).width;
  assert.equal(standard, 9.28515625); // 65 of Excel's pixels
  assert.equal((await defaultWidth({ defaultColWidth: 0 })).width, standard);
  assert.equal((await defaultWidth({ defaultColWidth: 9999 })).width, 255);
  const chosen = await defaultWidth(
    { defaultColWidth: 99 },
    { defaultColumnWidth: 73 }
  );
  assert.equal(chosen.width, standard);
});

test("Excel's standard column width is left unnamed", async () => {
  const cells = [{ r: 0, c: 0, v: { v: "x", m: "x" } }];
  const bytes = await exportToXlsx([
    { name: "S", celldata: cells, defaultColWidth: 71 },
  ]);
  assert.doesNotMatch(
    await zipText(bytes, "xl/worksheets/sheet1.xml"),
    /defaultColWidth/
  );
  const [sheet] = (await importXlsx(bytes)).sheets;
  assert.equal(sheet.defaultColWidth, 71);
  assert.equal(sheet.config.columnlen, undefined);
});
