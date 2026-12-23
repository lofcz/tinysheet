// Small crafted parts must not block the import. Each part below repeats an
// opening that is never closed; readers that try it again from every position
// need minutes for them, a forward-only reader milliseconds.
import test from "node:test";
import assert from "node:assert/strict";
import JSZip from "jszip";
import { cellMap, importXlsx, roundTrip } from "./helpers.mjs";

const LIMIT_MS = 5000;
const REPEAT = 20000;

const { bytes } = await roundTrip([
  {
    name: "S",
    order: 0,
    celldata: [
      { r: 0, c: 0, v: { v: 1, m: "1", ct: { fa: "General", t: "n" } } },
      {
        r: 1,
        c: 0,
        v: { v: true, m: "TRUE", ct: { fa: "General", t: "b" }, cb: 1 },
      },
    ],
  },
]);

const RELS =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/** The base workbook with an empty drawing (so the theme is read) and `parts`. */
async function withParts(parts) {
  const zip = await JSZip.loadAsync(bytes);
  const sheetPath = "xl/worksheets/sheet1.xml";
  const relsPath = "xl/worksheets/_rels/sheet1.xml.rels";
  assert.equal(zip.file(relsPath), null);
  const sheet = await zip.file(sheetPath).async("string");
  zip.file(
    sheetPath,
    sheet.replace(
      "</worksheet>",
      `<drawing xmlns:r="${RELS}" r:id="rId1"/></worksheet>`
    )
  );
  zip.file(
    relsPath,
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${RELS}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`
  );
  zip.file(
    "xl/drawings/drawing1.xml",
    '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"></xdr:wsDr>'
  );
  for (const [path, text] of Object.entries(parts)) {
    assert.ok(zip.file(path), `${path} is part of the workbook`);
    zip.file(path, text);
  }
  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}

async function importsQuickly(parts) {
  const book = await withParts(parts);
  const start = performance.now();
  const result = await importXlsx(book);
  const elapsed = performance.now() - start;
  assert.equal(cellMap(result.sheets[0]).get("0_0").v, 1);
  assert.ok(elapsed < LIMIT_MS, `took ${Math.round(elapsed)} ms`);
}

for (const [label, text] of [
  ["tags", "<".repeat(REPEAT)],
  ["instructions", "<?".repeat(REPEAT)],
  ["comments", "<!--".repeat(REPEAT)],
  ["CDATA sections", "<![CDATA[".repeat(REPEAT)],
  ["attribute names", `<a ${"b".repeat(REPEAT * 10)}>`],
]) {
  test(`a theme with unclosed ${label} imports without delay`, () =>
    importsQuickly({ "xl/theme/theme1.xml": text }));
}

test("a checkbox property bag with unclosed entries imports without delay", () =>
  importsQuickly({
    "xl/featurePropertyBag/featurePropertyBag.xml": `<FeaturePropertyBags><bag type="XFComplements">${'<a k="MappedFeaturePropertyBags" '.repeat(REPEAT)}</bag></FeaturePropertyBags>`,
  }));
