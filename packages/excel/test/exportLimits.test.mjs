// Sizes, positions and lengths Excel does not take must not reach the file.
import test from "node:test";
import assert from "node:assert/strict";
import { exportToXlsx } from "../dist/index.js";
import { importXlsx, zipText } from "./helpers.mjs";

const SHEET1 = "xl/worksheets/sheet1.xml";

const cell = (r, c, v, extra = {}) => ({
  r,
  c,
  v: { v, m: String(v), ct: { fa: "General", t: "g" }, ...extra },
});

const sheet = (extra = {}) => ({
  name: "S",
  celldata: [cell(0, 0, "x")],
  config: {},
  ...extra,
});

test("column widths and row heights stay in Excel's range", async () => {
  const bytes = await exportToXlsx([
    sheet({
      config: {
        columnlen: { 0: 5000, 1: -5, 16384: 90, foo: 4 },
        rowlen: { 0: 5000, 1: -3, 1048576: 30 },
        colhidden: { 20000: 0 },
        rowhidden: { "-1": 0 },
      },
    }),
  ]);
  const xml = await zipText(bytes, SHEET1);
  assert.deepEqual(
    [...xml.matchAll(/<col [^>]* width="([^"]*)"/g)].map((m) => m[1]),
    ["255", "0"]
  );
  assert.deepEqual(
    [...xml.matchAll(/ ht="([^"]*)"/g)].map((m) => m[1]),
    ["409.5", "0"]
  );
});

test("font sizes and text rotations stay in Excel's range", async () => {
  const styles = [
    { fs: 900 },
    { fs: 0 },
    { fs: -3 },
    { rt: 500 },
    { rt: -45 },
    { rt: 12.4 },
    { rt: 255 },
  ];
  const xml = await zipText(
    await exportToXlsx([
      sheet({ celldata: styles.map((style, r) => cell(r, 0, "x", style)) }),
    ]),
    "xl/styles.xml"
  );
  assert.deepEqual(
    [...xml.matchAll(/<sz val="([^"]*)"/g)].map((m) => m[1]),
    ["11", "409"]
  );
  assert.deepEqual(
    [...xml.matchAll(/textRotation="([^"]*)"/g)].map((m) => m[1]),
    ["12", "255"]
  );
});

test("cells past the last row or column are left out", async () => {
  const xml = await zipText(
    await exportToXlsx([
      sheet({
        celldata: [cell(0, 0, 1), cell(0, 16384, 1), cell(1048576, 0, 1)],
      }),
    ]),
    SHEET1
  );
  assert.deepEqual(
    [...xml.matchAll(/<c r="([^"]*)"/g)].map((m) => m[1]),
    ["A1"]
  );
});

test("links are cut or left out where Office stops reading them", async () => {
  const bytes = await exportToXlsx([
    sheet({
      name: "R1C1",
      hyperlink: {
        "0_0": {
          linkType: "webpage",
          linkAddress: `https://example.com/${"a".repeat(3000)}`,
        },
        "1_0": {
          linkType: "webpage",
          linkAddress: "https://example.com/",
          linkTooltip: "t".repeat(300),
        },
        "2_0": { linkType: "sheet", linkAddress: "R1C1" },
      },
    }),
  ]);
  const links = (await zipText(bytes, SHEET1)).match(/<hyperlink [^>]*>/g);
  assert.equal(links.length, 2);
  assert.equal(/tooltip="(t*)"/.exec(links[0])[1].length, 255);
  // unquoted, R1C1 reads as a reference
  assert.match(links[1], /location="'R1C1'!A1"/);
});

test("table header cells carry the names of the columns", async () => {
  const bytes = await exportToXlsx([
    sheet({
      celldata: [cell(0, 0, "a"), cell(0, 1, "A"), cell(1, 0, "1")],
      tables: [
        {
          name: "Table1",
          range: { row: [0, 1], column: [0, 2] },
          columns: [{ name: "a" }, { name: "A" }, { name: "" }],
        },
      ],
    }),
  ]);
  const names = [
    ...(await zipText(bytes, "xl/tables/table1.xml")).matchAll(
      /<tableColumn [^>]*name="([^"]*)"/g
    ),
  ].map((m) => m[1]);
  assert.deepEqual(names, ["a", "A2", "Column3"]);
  const header = (await importXlsx(bytes)).sheets[0].celldata
    .filter((x) => x.r === 0)
    .map((x) => x.v.v);
  assert.deepEqual(header, names);
});

test("a formula Excel would repair is exported as its value", async () => {
  const xml = await zipText(
    await exportToXlsx([
      sheet({
        celldata: [
          cell(0, 0, 7, { f: `=1${"+1".repeat(4096)}` }),
          cell(1, 0, 8, { f: `=11${"+1".repeat(4095)}` }),
          cell(2, 0, "=", { f: "=" }),
        ],
        frozen: {
          type: "rangeBoth",
          range: { row_focus: 1048575, column_focus: 16383 },
        },
      }),
    ]),
    SHEET1
  );
  assert.equal(xml.match(/<f>/g).length, 1);
  assert.match(xml, /<c r="A1"[^>]*>(<is><t>|<v>)7</);
  assert.match(xml, /xSplit="16383" ySplit="1048575"/);
});
