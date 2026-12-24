// A small file may stand for more memory than a page has.
import test from "node:test";
import assert from "node:assert/strict";
import JSZip from "jszip";
import { api } from "@lofcz/tinysheet-core";
import {
  exportToXlsx,
  handleParseExcelRequest,
  parseExcel,
  parseExcelInWorker,
  sheetToCsv,
} from "../dist/index.js";
import { importXlsx, patchZip, zipText } from "./helpers.mjs";

const SHEET1 = "xl/worksheets/sheet1.xml";
const STRINGS = "xl/sharedStrings.xml";
const cell = (r, c, v, extra) => ({
  r,
  c,
  v: {
    v,
    m: String(v),
    ct: { fa: "General", t: typeof v === "number" ? "n" : "g" },
    ...extra,
  },
});
const column = (count, value) =>
  Array.from({ length: count }, (_, r) => cell(r, 0, value));

/** A workbook whose first column shows one string item. */
async function repeated(item, count) {
  const bytes = await exportToXlsx([
    { name: "S", celldata: column(count, "text") },
  ]);
  return patchZip(bytes, {
    [STRINGS]: (xml) => xml.replace(/<si>.*<\/si>/s, `<si>${item}</si>`),
  });
}

test("a text of many cells is in memory and in the file once", async () => {
  const long = "x".repeat(1_000_000);
  const { sheets } = await importXlsx(await repeated(`<t>${long}\n</t>`, 3000));
  const [first, last] = [sheets[0].data[0][0], sheets[0].data[2999][0]];
  assert.equal(first.ct.s[0].v, `${long}\r\n`);
  assert.equal(first.ct.s, last.ct.s);
  const bytes = await exportToXlsx(sheets);
  assert.equal((await zipText(bytes, STRINGS)).match(/<si>/g).length, 1);
  assert.ok((await zipText(bytes, SHEET1)).length < 1_000_000);
  assert.throws(() => sheetToCsv(sheets[0]), /too large for a CSV/);
  // listing the cells copies them, not their texts
  assert.equal(sheets[0].celldata.length, 3000);
});

test("a picture used many times is in memory and in the file once", async () => {
  const picture = Buffer.concat([
    Buffer.from("89504e470d0a1a0a", "hex"),
    Buffer.alloc(3_000_000, 7),
  ]).toString("base64");
  const src = `data:image/png;base64,${picture}`;
  const images = Array.from({ length: 400 }, (_, i) => ({
    id: `i${i}`,
    src,
    left: 0,
    top: i * 20,
    width: 10,
    height: 10,
  }));
  const bytes = await exportToXlsx([
    { name: "S", images, celldata: [cell(0, 0, "", { img: { src } })] },
  ]);
  const media = Object.keys((await JSZip.loadAsync(bytes)).files).filter(
    (name) => /media\/./.test(name)
  );
  assert.ok(media.length <= 2, media.join());

  // to the page from a worker, which copies what it sends
  const { response } = await handleParseExcelRequest({
    type: "tinysheet:parseExcel",
    id: 1,
    input: bytes.slice().buffer,
  });
  const { texts, sheets } = response.result.source;
  assert.deepEqual(texts, [src]);
  assert.ok(JSON.stringify(sheets).length < 1_000_000);
  const listeners = new Set();
  const worker = {
    addEventListener: (type, fn) => type === "message" && listeners.add(fn),
    removeEventListener: (_type, fn) => listeners.delete(fn),
    postMessage: async (request) => {
      const answer = await handleParseExcelRequest(request);
      const data = structuredClone(answer.response);
      listeners.forEach((fn) => fn({ data }));
    },
  };
  const received = await parseExcelInWorker(worker, bytes, "a.xlsx");
  assert.equal(received.sheets[0].images.length, 400);
  assert.ok(received.sheets[0].images.every((image) => image.src === src));
});

test("a cell at the end of the grid does not stand for the whole grid", async () => {
  const bytes = await exportToXlsx([
    { name: "S", celldata: [cell(0, 0, 1), cell(1048575, 16383, "far")] },
  ]);
  const { sheets } = await importXlsx(bytes);
  await assert.rejects(exportToXlsx(sheets, { maxCells: 1 }), {
    name: "RangeError",
    message: /too large/,
  });
  // as the workbook on the page gives its sheets
  const live = api.getAllSheets({ luckysheetfile: [{ ...sheets[0] }] });
  assert.ok(Array.isArray(live[0].data));
  assert.equal(live[0].data[1048575][16383].v, "far");
  const again = await importXlsx(await exportToXlsx(live));
  assert.equal(again.sheets[0].data[1048575][16383].v, "far");
  assert.equal(again.sheets[0].data[0][0].v, 1);
  // rows the caller replaces count
  live[0].data[0] = [cell(0, 0, "mine").v];
  const changed = await importXlsx(
    await exportToXlsx([{ ...live[0], data: live[0].data.slice(0, 2) }])
  );
  assert.equal(changed.sheets[0].data[0][0].v, "mine");
});

test("a file that unfolds beyond the memory of a page is refused", async () => {
  const book = await exportToXlsx([{ name: "S", celldata: column(3, 1) }]);
  const refused = async (patches) =>
    assert.rejects(parseExcel(await patchZip(book, patches), "a.xlsx"), {
      name: "ExcelImportError",
      code: "too-large",
      message: /^The workbook is too large to open \(/,
    });
  await refused({
    "xl/styles.xml": (xml) =>
      xml.replace(
        /<cellXfs.*<\/cellXfs>/s,
        `<cellXfs>${"<xf/>".repeat(10_000_001)}</cellXfs>`
      ),
  });
  // more cells than the reader takes: 40 million
  await refused({
    [SHEET1]: (xml) =>
      xml.replace(
        /<sheetData>.*<\/sheetData>/s,
        `<sheetData>${`<row>${"<c/>".repeat(16000)}</row>`.repeat(2501)}</sheetData>`
      ),
  });
  const formula = `SUM(${"A1,".repeat(2600)}A1)`;
  const rows = Array.from(
    { length: 70_000 },
    (_, i) =>
      `<row r="${i + 2}"><c r="B${i + 2}"><f t="shared" si="0"/></c></row>`
  );
  await refused({
    [SHEET1]: (xml) =>
      xml.replace(
        /<sheetData>.*<\/sheetData>/s,
        `<sheetData><row r="1"><c r="B1"><f t="shared" ref="B1:B70001" si="0">${formula}</f></c></row>${rows.join("")}</sheetData>`
      ),
  });
});

test("a package of empty cells is refused before it is repaired", async () => {
  const book = await exportToXlsx([{ name: "S", celldata: column(3, 1) }]);
  // of three spellings in no order, which packs like a sheet with contents
  const spellings = ["<c/>", "<c />", "<c></c>"];
  let seed = 1;
  const row = Array.from({ length: 15_000 }, () => {
    seed = (seed * 48271) % 2147483647;
    return spellings[seed % 3];
  }).join("");
  const cells = (rows) => `<row>${row}</row>`.repeat(rows);
  // Windows separators are what the package is repaired for
  const packed = async (rows) => {
    const zip = await JSZip.loadAsync(book);
    const sheet = await zip.file(SHEET1).async("string");
    zip.remove(SHEET1);
    zip.file(
      SHEET1.replaceAll("/", "\\"),
      sheet.replace(
        /<sheetData>.*<\/sheetData>/s,
        () => `<sheetData>${cells(rows)}</sheetData>`
      )
    );
    return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
  };
  const bytes = await packed(800);
  const input = bytes.slice().buffer;
  const message = /^The workbook is too large to open \(.* has \d+ elements/;
  await assert.rejects(parseExcel(bytes, "a.xlsx"), {
    code: "too-large",
    message,
  });
  const { response } = await handleParseExcelRequest({
    type: "tinysheet:parseExcel",
    id: 1,
    input,
  });
  assert.match(response.error, message);
  const { sheets } = await importXlsx(await packed(1));
  assert.equal(sheets.length, 1);
});
