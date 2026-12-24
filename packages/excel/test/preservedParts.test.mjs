// Parts of a preserved workbook that mergeXlsxEdits leaves unfinished.
import test from "node:test";
import assert from "node:assert/strict";
import JSZip from "jszip";
import { exportToXlsx } from "../dist/index.js";
import { importXlsx, patchZip, zipText } from "./helpers.mjs";

const cell = (r, c, v) => ({
  r,
  c,
  v: { v, m: String(v), ct: { fa: "General", t: "n" } },
});
const range = { sheetId: "a", row: [0, 1], column: [0, 0] };
const chart = {
  id: "c",
  type: "column",
  left: 0,
  top: 0,
  width: 600,
  height: 400,
  series: [{ name: "s", values: range }],
};
const at = (r, c) => ({ r, c, dx: 0, dy: 0 });

async function preserved(source) {
  const imported = await importXlsx(source);
  const sheets = imported.sheets.map((s) => ({ ...s }));
  return exportToXlsx(sheets, { preservation: imported.preservation });
}

test("a chart sheet is written and preserved as its schema has it", async () => {
  const source = await exportToXlsx([
    { id: "a", name: "A", celldata: [cell(0, 0, 1), cell(1, 0, 2)] },
    {
      id: "b",
      name: "Chart",
      chartSheet: true,
      charts: [chart],
      pageSetup: { orientation: "landscape", scale: 80 },
    },
  ]);
  const sheetPath = Object.keys((await JSZip.loadAsync(source)).files).find(
    (name) => /^xl\/chartsheets\/[^/]+\.xml$/.test(name)
  );
  assert.match(
    await zipText(source, sheetPath),
    /<pageSetup orientation="landscape"\/>/
  );
  const drawing = await zipText(
    await preserved(source),
    "xl/drawings/drawing1.xml"
  );
  assert.equal(drawing.match(/<xdr:pos\b/g).length, 1);
});

test("a shape keeps its link to a place in the workbook", async () => {
  const DRAWING = "xl/drawings/drawing1.xml";
  const RELS = "xl/drawings/_rels/drawing1.xml.rels";
  const link =
    '<Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="#A!B2"/>';
  const source = await patchZip(
    await exportToXlsx([
      {
        name: "A",
        celldata: [cell(0, 0, 1)],
        shapes: [
          { id: "s", name: "s", prst: "rect", from: at(1, 1), to: at(3, 3) },
        ],
      },
    ]),
    {
      [DRAWING]: (xml) =>
        xml.replace(
          /<xdr:cNvPr ([^>]*)\/>/,
          '<xdr:cNvPr $1><a:hlinkClick xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId7"/></xdr:cNvPr>'
        ),
      [RELS]: (xml) =>
        (
          xml ??
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
        ).replace("</Relationships>", `${link}</Relationships>`),
    }
  );
  const kept = await preserved(source);
  assert.match(await zipText(kept, DRAWING), /r:id="rId7"/);
  assert.match(
    await zipText(kept, RELS),
    /<Relationship Id="rId7"[^>]* Target="#A!B2"/
  );
});

test("styles with extensions of another program stay well formed", async () => {
  const source = await patchZip(
    await exportToXlsx([
      {
        name: "A",
        celldata: [cell(0, 0, 1)],
        luckysheet_conditionformat_save: [
          {
            type: "default",
            conditionName: "greaterThan",
            conditionValue: [0],
            cellrange: [{ row: [0, 1], column: [0, 0] }],
            format: { textColor: "#ff0000" },
          },
        ],
      },
    ]),
    {
      "xl/styles.xml": (xml) =>
        xml.replace(
          /<dxf>([\s\S]*?)<\/dxf>/,
          '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="hs" xmlns:hs="http://schemas.haansoft.com/office/spreadsheet/8.0"><dxf hs:applyExtension="1">$1</dxf></mc:Choice><mc:Fallback><dxf>$1</dxf></mc:Fallback></mc:AlternateContent>'
        ),
    }
  );
  const styles = await zipText(await preserved(source), "xl/styles.xml");
  assert.match(styles, / hs:applyExtension="1"/);
  assert.match(styles, /<styleSheet\b[^>]* xmlns:hs="[^"]+"/);
  assert.match(styles, /<styleSheet\b[^>]* mc:Ignorable="hs"/);
});

test("thousands of names nobody edited are preserved without delay", async () => {
  const count = 20000;
  const definedNames = Array.from({ length: count }, (_, i) => ({
    name: `Name_${i}`,
    refersTo: i % 2 ? `=A!$A$${i + 1}` : "=#REF!",
    ...(i % 5 === 0 ? { hidden: true } : {}),
  }));
  const source = await exportToXlsx([
    { id: "x", name: "First", celldata: [cell(0, 0, 1)], definedNames },
    {
      id: "a",
      name: "A",
      celldata: [cell(0, 0, 1)],
      definedNames: [
        { name: "Local", refersTo: "=5", local: true },
        { name: "Total", refersTo: "=SUM(A!$A$1:$A$2)", local: true },
      ],
    },
  ]);
  const imported = await importXlsx(source);
  const [first, second] = imported.sheets;
  const started = Date.now();
  const kept = await exportToXlsx(
    [
      { ...second, order: 0 },
      {
        ...first,
        order: 1,
        definedNames: first.definedNames
          .filter(({ name }) => name !== "Name_7")
          .map((d) => (d.name === "Name_9" ? { ...d, refersTo: "=9" } : d)),
      },
    ],
    { preservation: imported.preservation }
  );
  assert.ok(Date.now() - started < 20000, `${Date.now() - started} ms`);
  const xml = await zipText(kept, "xl/workbook.xml");
  const written = new Map(
    [...xml.matchAll(/<definedName ([^>]*)>([^<]*)</g)].map(([, a, text]) => [
      /name="([^"]*)"/.exec(a)[1],
      [text, /localSheetId="(\d+)"/.exec(a)?.[1], /hidden="1"/.test(a)],
    ])
  );
  assert.equal(written.size, count + 1);
  assert.equal(written.get("Name_9")[0], "9");
  assert.deepEqual(written.get("Name_5"), ["A!$A$6", undefined, true]);
  assert.deepEqual(written.get("Local"), ["5", "0", false]);
  assert.deepEqual(written.get("Total"), ["SUM(A!$A$1:$A$2)", "0", false]);
  assert.ok(xml.indexOf("</sheets>") < xml.indexOf("<definedNames>"));
  assert.equal(xml.match(/<definedNames>/g).length, 1);
});
