// Sheets with settings that have no place in a workbook, and pictures that
// need company there.
import test from "node:test";
import assert from "node:assert/strict";
import JSZip from "jszip";
import { exportToXlsx } from "../dist/index.js";
import { importXlsx, readWorkbook, zipText } from "./helpers.mjs";

const SHEET1 = "xl/worksheets/sheet1.xml";
const cell = (r, c, v, extra = {}) => ({
  r,
  c,
  v: { v, m: String(v), ct: { fa: "General", t: "g" }, ...extra },
});
const sheet = (extra = {}) => ({
  name: "S",
  celldata: [cell(0, 0, "x")],
  ...extra,
});
const exported = async (extra) =>
  readWorkbook(await exportToXlsx([sheet(extra)]));

test("one setting outside Excel's grid or limits does not stop an export", async () => {
  const range = (row, column = [0, 0]) => ({ row, column });
  const rule = (extra) => ({
    type: "default",
    conditionName: "greaterThan",
    conditionValue: [1],
    conditionRange: [],
    format: { textColor: "#ff0000" },
    cellrange: [range([0, 5])],
    ...extra,
  });
  const table = (name, row, column = [0, 0]) => ({
    name,
    range: { row, column },
    columns: [{ name: "x" }],
  });
  const damaged = {
    cells: {
      celldata: [cell(0, 0, "x"), cell(1e9, 0, "y"), cell(0.5, 0, "z")],
    },
    rowHeight: { defaultRowHeight: NaN, defaultColWidth: 1e20 },
    outline: { config: { rowOutlineLevel: { 1: 0.5, 2: 12, 3: "x" } } },
    merges: {
      tables: [table("Orders", [0, 3])],
      config: {
        merge: {
          a: { r: 1, c: 0, rs: 2, cs: 2 },
          b: { r: 5, c: 1048576, rs: 2, cs: 2 },
          c: { r: 9, c: 1, rs: 1e9, cs: 2 },
        },
      },
    },
    borders: {
      config: {
        borderInfo: [
          {
            rangeType: "range",
            borderType: "border-all",
            style: "0",
            range: [range([0, 1]), range([0.5, 2])],
          },
          { rangeType: "cell", value: { row_index: null, col_index: 1 } },
        ],
      },
    },
    rules: {
      luckysheet_conditionformat_save: [
        rule(),
        rule({ cellrange: [range([-1, 4])] }),
        rule({ cellrange: [range([2, 1e9])], format: { textColor: 7 } }),
        rule({ type: "icons", iconSet: { name: "?", thresholds: [] } }),
        rule({ type: "dataBar", dataBar: { color: 1, min: { type: "?" } } }),
      ],
    },
    tables: {
      tables: [
        table("two words", [0, 3]),
        table("A1", [0, 3]),
        table("Good", [0, 3]),
        table("good", [9, 12]),
        table("Overlaps", [2, 5]),
      ],
    },
    spill: {
      celldata: [
        cell(0, 0, 1, { f: "=SEQUENCE(3)", spill: { rs: 1e9, cs: 1 } }),
        cell(1, 0, 2, { f: "=1+1" }),
      ],
    },
    comments: {
      threadedComments: [
        { id: "a", r: -1, c: 0, text: "t", author: { name: "N" }, replies: [] },
        { id: "b", r: 0, c: 0, text: "t", author: { name: 5 }, replies: [] },
      ],
    },
    page: {
      pageSetup: {
        scale: "big",
        pageOrder: "?",
        cellErrors: "?",
        firstPageNumber: -1,
        printQuality: "x",
        margins: { left: NaN, right: 99 },
        rowBreaks: [0.5, 3, 1e9],
      },
    },
    calculation: {
      calcSettings: { mode: '"<x>', maxIterations: -1, maxChange: "x" },
    },
    protection: {
      config: {
        authority: {
          sheet: 1,
          hashValue: "not base64",
          spinCount: -1,
          allowRangeList: [
            { name: "R", sqref: "=S!$A$1:$B$2" },
            { name: "R", sqref: "?" },
            { name: "r", sqref: "C1" },
          ],
        },
      },
    },
    charts: {
      id: "a",
      charts: [
        {
          id: "c",
          type: "column",
          left: 0,
          top: 0,
          width: 300,
          height: 200,
          series: [
            { values: { sheetId: "a", row: [0, 1], column: [0, 1e9] } },
            { values: { sheetId: "a", row: [0.5, 1], column: [0, 0] } },
          ],
        },
      ],
    },
    names: { name: 2026, definedNames: [{ name: "A", refersTo: 5 }] },
  };
  for (const [what, extra] of Object.entries(damaged))
    await assert.doesNotReject(exported(extra), what);

  const { worksheets } = await exported(damaged.tables);
  assert.deepEqual(
    worksheets[0].tables.map(({ name }) => name),
    ["Good"]
  );
  const xml = await zipText(
    await exportToXlsx([sheet(damaged.protection)]),
    SHEET1
  );
  assert.match(
    xml,
    /<protectedRanges><protectedRange sqref="A1:B2" name="R"\/><protectedRange sqref="C1" name="r_2"\/><\/protectedRanges>/
  );
  assert.doesNotMatch(xml, /hashValue|spinCount/);
});

test("an export leaves the sheets it was given alone", async () => {
  const sheets = [
    sheet({
      config: {
        rowlen: { 1: -4 },
        merge: { a: { r: -1, c: 0, rs: 1, cs: 1 } },
      },
      tables: [{ name: "a b", range: { row: [0, 1], column: [0, 0] } }],
    }),
  ];
  const before = JSON.stringify(sheets);
  await exportToXlsx(sheets);
  assert.equal(JSON.stringify(sheets), before);
});

test("SVG pictures are exported and come back", async () => {
  const svg =
    '<svg xmlns="http://www.w3.org/2000/svg" width="9" height="9"><title>č</title><rect width="9" height="9" fill="red"/></svg>';
  const picture = (src, left) => ({
    id: `i${left}`,
    src,
    left,
    top: 0,
    width: 90,
    height: 60,
  });
  const bytes = await exportToXlsx([
    sheet({
      images: [
        picture(
          `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`,
          0
        ),
        picture(
          `data:image/svg+xml;base64,${Buffer.from(svg).toString("base64")}`,
          200
        ),
      ],
    }),
  ]);
  const zip = await JSZip.loadAsync(bytes);
  const xml = await zip.file("xl/drawings/drawing1.xml").async("string");
  const rels = await zip
    .file("xl/drawings/_rels/drawing1.xml.rels")
    .async("string");
  const blips = [
    ...xml.matchAll(
      /<a:blip r:embed="(\w+)"><a:extLst><a:ext uri="\{96DAC541-7B7A-43D3-8B79-37D633B846F1\}"><asvg:svgBlip [^>]*r:embed="(\w+)"/g
    ),
  ];
  assert.equal(blips.length, 2);
  assert.doesNotMatch(xml, /tinysheet-svg/);
  const target = (id) =>
    new RegExp(`Id="${id}"[^>]*Target="\\.\\./([^"]*)"`).exec(rels)[1];
  for (const [, png, vector] of blips) {
    assert.match(target(png), /\.png$/);
    assert.equal(await zip.file(`xl/${target(vector)}`).async("string"), svg);
  }
  assert.match(
    await zipText(bytes, "[Content_Types].xml"),
    /<Default Extension="svg" ContentType="image\/svg\+xml"\/>/
  );
  const { images } = (await importXlsx(bytes)).sheets[0];
  assert.deepEqual(
    images.map(({ src, width, height }) => [
      Buffer.from(src.split("base64,")[1], "base64").toString(),
      src.split(";")[0],
      width,
      height,
    ]),
    Array(2).fill([svg, "data:image/svg+xml", 90, 60])
  );
});
