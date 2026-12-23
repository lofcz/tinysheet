// Written packages must be what Excel reads: well formed, in range and
// carrying the values of the sheet (ECMA-376, MS-OI29500, MS-XLSX).
import test from "node:test";
import assert from "node:assert/strict";
import { addRelationship, exportToXlsx, setTagAttr } from "../dist/index.js";
import { importXlsx, zipText } from "./helpers.mjs";

const SHEET1 = "xl/worksheets/sheet1.xml";

const cell = (r, c, v) => ({
  r,
  c,
  v: { v, m: String(v), ct: { fa: "General", t: "g" } },
});

const sheet = (extra = {}) => ({
  name: "S",
  celldata: [cell(0, 0, "x")],
  config: {},
  ...extra,
});

function tableSheet(values, table) {
  return sheet({
    celldata: values.map((v, r) => cell(r, 0, v)),
    tables: [
      {
        name: "Table1",
        range: { row: [0, values.length - 1], column: [0, 0] },
        columns: [{ name: values[0] }],
        ...table,
      },
    ],
  });
}

test("a table filter keeps values with $ and line breaks", async () => {
  const sheets = [
    tableSheet(["Price", "$100", "$1", "a\nb", "gone"], {
      filters: {
        0: { condition: { type: "values", hidden: ["gone"] } },
      },
    }),
  ];
  const xml = await zipText(await exportToXlsx(sheets), "xl/tables/table1.xml");
  assert.deepEqual(
    [...xml.matchAll(/<filter val="([^"]*)"/g)].map((m) => m[1]),
    ["$100", "$1", "a&#10;b"]
  );
  assert.equal(xml.match(/<table /g).length, 1);
});

test("slicer names, captions and drawings keep $ sequences", async () => {
  const bytes = await exportToXlsx([
    tableSheet(["Price", "1"], {
      slicers: [
        {
          name: "Slicer_$&",
          caption: "$& and $'",
          column: "Price",
          r: 1,
          c: 3,
        },
      ],
    }),
  ]);
  assert.match(
    await zipText(bytes, "xl/workbook.xml"),
    /<definedName name="Slicer_\$&amp;">/
  );
  const drawing = await zipText(bytes, "xl/drawings/drawing1.xml");
  assert.match(drawing, /name="\$&amp; and \$'"/);
  assert.equal(drawing.match(/<\/xdr:wsDr>/g).length, 1);
});

test("links to addresses and sheets with $ stay whole", async () => {
  const url = "https://example.com/?a=$&b=$'";
  const bytes = await exportToXlsx([
    sheet({
      name: "Cost$",
      hyperlink: {
        "3_0": { linkType: "webpage", linkAddress: url },
        "4_0": { linkType: "cellrange", linkAddress: "Cost$!B2" },
        "5_0": { linkType: "sheet", linkAddress: "Cost$" },
      },
    }),
  ]);
  const rels = await zipText(bytes, "xl/worksheets/_rels/sheet1.xml.rels");
  assert.match(rels, /Target="https:\/\/example\.com\/\?a=\$&amp;b=\$'"/);
  assert.equal(rels.match(/<\/Relationships>/g).length, 1);
  const xml = await zipText(bytes, SHEET1);
  assert.match(xml, /ref="A5" location="'Cost\$'!B2"/);
  assert.match(xml, /ref="A6" location="'Cost\$'!A1"/);
  const links = (await importXlsx(bytes)).sheets[0].hyperlink;
  assert.equal(links["3_0"].linkAddress, url);
});

test("package helpers insert text literally", () => {
  assert.equal(setTagAttr('<a b="1"/>', "b", "$1$&"), '<a b="$1$&amp;"/>');
  assert.equal(setTagAttr("<a/>", "b", "$1"), '<a b="$1"/>');
  const { xml } = addRelationship(null, "t", "x$'y", true);
  assert.match(xml, /Target="x\$'y"/);
  assert.equal(xml.match(/<\/Relationships>/g).length, 1);
});
