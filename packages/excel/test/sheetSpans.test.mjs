// References to other sheets, 3-D references among them, in xlsx.
import test from "node:test";
import assert from "node:assert/strict";
import { exportToXlsx } from "../dist/index.js";
import {
  cellMap,
  importXlsx,
  patchZip,
  roundTrip,
  sheetByName,
  zipText,
} from "./helpers.mjs";

const FORMULAS = [
  "=SUM(Jan:Mar!A1)",
  "=SUM('Jan 2026:Dec 2026'!B2:B5)",
  "=SUM('It''s:Q1'!$A$1:$B$2)",
  "=SUM(Jan:Mar!A:A,Jan:Mar!$1:$3)",
  "=VSTACK(Jan:Mar!A1:B2)",
  "=SHEETS(Jan:Mar!A1)",
  "='It''s'!A1+SUM('Dec 2026'!A:A)+'Q1'!B2",
];
const NAMES = ["Main", "Jan", "Mar", "Jan 2026", "Dec 2026", "It's", "Q1"];

const book = (formulas) =>
  NAMES.map((name, i) => ({
    name,
    order: i,
    celldata: i
      ? [{ r: 0, c: 0, v: { v: i, m: String(i) } }]
      : formulas.map((f, r) => ({ r, c: 0, v: { f, v: 1, m: "1" } })),
  }));

test("references to several sheets come back as they were", async () => {
  const sheets = book(FORMULAS);
  sheets[0].definedNames = [{ name: "Months", refersTo: "=Jan:Mar!$A$1" }];
  const { bytes, result } = await roundTrip(sheets);
  const main = sheetByName(result, "Main");
  const cells = cellMap(main);
  assert.deepEqual(
    FORMULAS.map((_f, r) => cells.get(`${r}_0`).f),
    FORMULAS
  );
  const xml = await zipText(bytes, "xl/worksheets/sheet1.xml");
  assert.match(xml, /<f[^>]*>SUM\('Jan 2026:Dec 2026'!B2:B5\)</);
  assert.match(xml, /<f[^>]*>_xlfn\.VSTACK\(Jan:Mar!A1:B2\)</);
  assert.match(
    await zipText(bytes, "xl/workbook.xml"),
    /<definedName name="Months"[^>]*>Jan:Mar!\$A\$1</
  );
  const names = result.sheets.flatMap((s) => s.definedNames ?? []);
  assert.deepEqual(
    names.map((d) => d.refersTo),
    ["=Jan:Mar!$A$1"]
  );
});

test("a shared formula moves the cells, not the sheets", async () => {
  const bytes = await exportToXlsx(book(["=1", "=2", "=3"]));
  const shared = await patchZip(bytes, {
    "xl/worksheets/sheet1.xml": (xml) =>
      xml
        .replace(
          /<f>1<\/f>/,
          '<f t="shared" ref="A1:A3" si="0">SUM(Jan:Mar!A1,Jan:Mar!A:A)+SUM(Jan:Mar!1:1)</f>'
        )
        .replace(/<f>[23]<\/f>/g, '<f t="shared" si="0"/>'),
  });
  const cells = cellMap((await importXlsx(shared)).sheets[0]);
  assert.equal(
    cells.get("2_0").f,
    "=SUM(Jan:Mar!A3,Jan:Mar!A:A)+SUM(Jan:Mar!3:3)"
  );
});

test("a shared formula to the right moves the columns, not the sheets", async () => {
  const sheets = book([]);
  sheets[0].celldata = [0, 1].map((c) => ({
    r: 0,
    c,
    v: { f: `=${c + 1}`, v: 1, m: "1" },
  }));
  const shared = await patchZip(await exportToXlsx(sheets), {
    "xl/worksheets/sheet1.xml": (xml) =>
      xml
        .replace(
          /<f>1<\/f>/,
          '<f t="shared" ref="A1:B1" si="0">SUM(Jan:Mar!A1,Jan:Mar!A:A)</f>'
        )
        .replace(/<f>2<\/f>/, '<f t="shared" si="0"/>'),
  });
  const cells = cellMap((await importXlsx(shared)).sheets[0]);
  assert.equal(cells.get("0_1").f, "=SUM(Jan:Mar!B1,Jan:Mar!B:B)");
});
