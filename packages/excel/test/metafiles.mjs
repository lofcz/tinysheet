// Metafiles in workbooks: a canvas that notes what is drawn on it.
import assert from "node:assert/strict";
import { afterEach, beforeEach } from "node:test";
import JSZip from "jszip";
import { importXlsx } from "./helpers.mjs";

const LIMIT_MS = 5000;

/** A canvas that notes what is drawn, in canvas pixels. */
function fakeDocument(canvases) {
  const context = () => {
    let m = [1, 0, 0, 1, 0, 0];
    const stack = [];
    let points = [];
    const at = (x, y) => [
      Math.round((x * m[0] + y * m[2] + m[4]) * 100) / 100,
      Math.round((x * m[1] + y * m[3] + m[5]) * 100) / 100,
    ];
    const mult = (a, b, c, d, e, f) => {
      m = [
        m[0] * a + m[2] * b,
        m[1] * a + m[3] * b,
        m[0] * c + m[2] * d,
        m[1] * c + m[3] * d,
        m[0] * e + m[2] * f + m[4],
        m[1] * e + m[3] * f + m[5],
      ];
    };
    const ctx = {
      calls: [],
      scale: (x, y) => mult(x, 0, 0, y, 0, 0),
      translate: (x, y) => mult(1, 0, 0, 1, x, y),
      transform: mult,
      save: () => stack.push(m),
      restore: () => (m = stack.pop()),
      beginPath: () => (points = []),
      moveTo: (x, y) => points.push(at(x, y)),
      lineTo: (x, y) => points.push(at(x, y)),
      bezierCurveTo: (a, b, c, d, x, y) => points.push(at(x, y)),
      closePath() {},
      setLineDash: (dash) => (ctx.dash = dash.map(Number)),
      clip: () => ctx.calls.push({ op: "clip", points }),
      createPattern: (tile) => ({
        tile: Array.from(tile.getContext().image),
      }),
      createLinearGradient: (...line) => {
        const stops = [];
        return { line, stops, addColorStop: (...stop) => stops.push(stop) };
      },
      fill: (rule) =>
        ctx.calls.push({ op: "fill", points, rule, color: ctx.fillStyle }),
      stroke: () =>
        ctx.calls.push({
          op: "stroke",
          points,
          width: ctx.lineWidth,
          dash: ctx.dash,
        }),
      fillText: (text, x, y) =>
        ctx.calls.push({
          op: "text",
          text,
          at: at(x, y),
          upright: m[0] > 0 && m[3] > 0,
          align: ctx.textAlign,
          font: ctx.font,
        }),
      createImageData: (w, h) => ({ data: new Uint8ClampedArray(w * h * 4) }),
      putImageData: (image) => (ctx.image = image.data),
      drawImage: (canvas) =>
        ctx.calls.push({
          op: "image",
          from: at(0, 0),
          to: at(canvas.width, canvas.height),
          data: Array.from(canvas.getContext().image.subarray(0, 4096)),
        }),
    };
    return ctx;
  };
  return {
    createElement: () => {
      const ctx = context();
      const canvas = {
        width: 300,
        height: 150,
        getContext: () => ctx,
        setAttribute() {},
        toDataURL: () => "data:image/png;base64,AAAA",
      };
      canvases.push(canvas);
      return canvas;
    },
  };
}

/** A workbook with a picture. */
export async function book(bytes, type = "emf") {
  const zip = new JSZip();
  const rel =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const types = "application/vnd.openxmlformats-";
  zip.file(
    "[Content_Types].xml",
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="${types}package.relationships+xml"/><Default Extension="emf" ContentType="image/x-emf"/><Override PartName="/xl/workbook.xml" ContentType="${types}officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${types}officedocument.spreadsheetml.worksheet+xml"/></Types>`
  );
  zip.file(
    "_rels/.rels",
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`
  );
  zip.file(
    "xl/workbook.xml",
    `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${rel}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`
  );
  zip.file(
    "xl/_rels/workbook.xml.rels",
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`
  );
  zip.file(
    "xl/worksheets/sheet1.xml",
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>'
  );
  zip.file(`xl/media/image1.${type}`, bytes);
  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}

let canvases = [];
beforeEach(() => {
  canvases = [];
  globalThis.document = fakeDocument(canvases);
  globalThis.window = { devicePixelRatio: 1 };
});
afterEach(() => {
  delete globalThis.document;
  delete globalThis.window;
});

/** Imports a workbook with the metafile; its canvas and what was drawn. */
export async function drawFile(file, type) {
  canvases.length = 0;
  const bytes = await book(file, type);
  const start = performance.now();
  const result = await importXlsx(bytes);
  const ms = performance.now() - start;
  assert.ok(ms < LIMIT_MS, `took ${Math.round(ms)} ms`);
  assert.equal(result.sheets.length, 1);
  const [canvas] = canvases;
  return { canvas, calls: canvas.getContext().calls };
}
