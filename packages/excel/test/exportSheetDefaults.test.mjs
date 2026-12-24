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
  // px = (width - 0.83) * 8 + 5, in steps of 1/256 character
  const { bytes, width } = await defaultWidth({ defaultColWidth: 99 });
  assert.ok(Math.abs(width - 12.58) < 1 / 256);
  const [sheet] = (await importXlsx(bytes)).sheets;
  assert.equal(sheet.defaultColWidth, 99);
  assert.equal(sheet.config.columnlen[0], 99);
});

test("the default column width falls back to 73 px, an option wins", async () => {
  const standard = (await defaultWidth({})).width;
  assert.ok(Math.abs(standard - 9.33) < 1 / 256);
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
