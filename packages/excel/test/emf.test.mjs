// Enhanced metafiles ([MS-EMF]) in imported workbooks: what is drawn on the
// canvas, and files whose records lie about their sizes.
import assert from "node:assert/strict";
import { afterEach, beforeEach, test } from "node:test";
import JSZip from "jszip";
import { importXlsx } from "./helpers.mjs";

const LIMIT_MS = 5000;

const R = {
  HEADER: 1,
  POLYGON: 3,
  POLYLINE: 4,
  SETWINDOWEXTEX: 9,
  SETWINDOWORGEX: 10,
  SETVIEWPORTEXTEX: 11,
  EOF: 14,
  SETMAPMODE: 17,
  SETTEXTALIGN: 22,
  MOVETOEX: 27,
  SAVEDC: 33,
  RESTOREDC: 34,
  SETWORLDTRANSFORM: 35,
  SELECTOBJECT: 37,
  CREATEPEN: 38,
  CREATEBRUSHINDIRECT: 39,
  DELETEOBJECT: 40,
  ELLIPSE: 42,
  RECTANGLE: 43,
  LINETO: 54,
  BEGINPATH: 59,
  ENDPATH: 60,
  FILLPATH: 62,
  COMMENT: 70,
  STRETCHDIBITS: 81,
  EXTCREATEFONTINDIRECTW: 82,
  EXTTEXTOUTW: 84,
  POLYPOLYGON: 8,
  SETBKMODE: 18,
  SETTEXTCOLOR: 24,
  SETBKCOLOR: 25,
  EXCLUDECLIPRECT: 29,
  INTERSECTCLIPRECT: 30,
  SCALEWINDOWEXTEX: 32,
  ANGLEARC: 41,
  ROUNDRECT: 44,
  ARC: 45,
  PIE: 47,
  SELECTPALETTE: 48,
  CREATEPALETTE: 49,
  SETARCDIRECTION: 57,
  EXTSELECTCLIPRGN: 75,
  BITBLT: 76,
  STRETCHBLT: 77,
  MASKBLT: 78,
  PLGBLT: 79,
  SETDIBITSTODEVICE: 80,
  EXTTEXTOUTA: 83,
  CREATEMONOBRUSH: 93,
  ALPHABLEND: 114,
  TRANSPARENTBLT: 116,
  GRADIENTFILL: 118,
};

const words = (...values) => {
  const out = Buffer.alloc(values.length * 4);
  values.forEach((v, i) => out.writeUInt32LE(v >>> 0, i * 4));
  return out;
};
const record = (type, ...values) =>
  Buffer.concat([words(type, 8 + values.length * 4), words(...values)]);
const header = (l = 0, t = 0, r = 100, b = 50) =>
  record(R.HEADER, l, t, r, b, ...new Array(18).fill(0));
const EOF = record(R.EOF, 0, 0, 20);
const RED = 0x0000ff;
const redBrush = [
  record(R.CREATEBRUSHINDIRECT, 1, 0, RED, 0),
  record(R.SELECTOBJECT, 1),
];
const noPen = record(R.SELECTOBJECT, 0x80000008);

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

async function book(emf) {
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
  zip.file("xl/media/image1.emf", emf);
  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}

let canvases;
beforeEach(() => {
  canvases = [];
  globalThis.document = fakeDocument(canvases);
  globalThis.window = { devicePixelRatio: 1 };
});
afterEach(() => {
  delete globalThis.document;
  delete globalThis.window;
});

/** Import a workbook with the metafile; its canvas and what was drawn. */
async function draw(...records) {
  canvases.length = 0;
  const bytes = await book(Buffer.concat(records));
  const start = performance.now();
  const result = await importXlsx(bytes);
  const ms = performance.now() - start;
  assert.ok(ms < LIMIT_MS, `took ${Math.round(ms)} ms`);
  assert.equal(result.sheets.length, 1);
  const [canvas] = canvases;
  return { canvas, calls: canvas.getContext().calls };
}

const BOX = [
  [10, 5],
  [30, 5],
  [30, 25],
  [10, 25],
];

test("shapes are drawn the right way up", async () => {
  const { canvas, calls } = await draw(
    header(),
    ...redBrush,
    noPen,
    record(R.RECTANGLE, 10, 5, 30, 25),
    EOF
  );
  assert.deepEqual([canvas.width, canvas.height], [100, 50]);
  assert.deepEqual(calls, [
    { op: "fill", points: BOX, rule: "evenodd", color: "rgba(255,0,0,1)" },
  ]);
});

test("the page starts at the corner of the bounds", async () => {
  const { canvas, calls } = await draw(
    header(200, 100, 300, 150),
    noPen,
    record(R.RECTANGLE, 210, 105, 230, 125),
    EOF
  );
  assert.deepEqual([canvas.width, canvas.height], [100, 50]);
  assert.deepEqual(calls[0].points, BOX);
});

test("window, viewport and world transforms work together", async () => {
  const f32 = (v) => {
    const b = Buffer.alloc(4);
    b.writeFloatLE(v);
    return b.readUInt32LE();
  };
  const { calls } = await draw(
    header(),
    record(R.SETMAPMODE, 8),
    record(R.SETWINDOWEXTEX, 1000, 500),
    record(R.SETVIEWPORTEXTEX, 100, 50),
    record(R.SETWINDOWORGEX, 100, 50),
    record(R.SETWORLDTRANSFORM, ...[2, 0, 0, 2, 0, 0].map(f32)),
    noPen,
    record(R.RECTANGLE, 100, 50, 200, 150),
    EOF
  );
  assert.deepEqual(calls[0].points, BOX);
});

test("lines outside a path are drawn, with a thin pen too", async () => {
  const { calls } = await draw(
    header(),
    record(R.CREATEPEN, 1, 0, 0, 0, RED),
    record(R.SELECTOBJECT, 1),
    record(R.MOVETOEX, 1, 2),
    record(R.LINETO, 30, 2),
    record(R.LINETO, 30, 20),
    EOF
  );
  assert.deepEqual(
    calls.map((c) => [c.op, c.points, c.width]),
    [
      [
        "stroke",
        [
          [1, 2],
          [30, 2],
        ],
        1,
      ],
      [
        "stroke",
        [
          [30, 2],
          [30, 20],
        ],
        1,
      ],
    ]
  );
});

test("figures between BEGINPATH and ENDPATH make one path", async () => {
  const square = (a, b) => [a, a, b, a, b, b, a, b];
  const { calls } = await draw(
    header(),
    ...redBrush,
    record(R.BEGINPATH),
    record(R.POLYGON, 0, 0, 0, 0, 4, ...square(0, 40)),
    record(R.POLYGON, 0, 0, 0, 0, 4, ...square(10, 30)),
    record(R.ENDPATH),
    record(R.FILLPATH, 0, 0, 0, 0),
    record(R.FILLPATH, 0, 0, 0, 0),
    record(
      R.POLYPOLYGON,
      0,
      0,
      0,
      0,
      2,
      8,
      4,
      4,
      ...square(0, 40),
      ...square(10, 30)
    ),
    EOF
  );
  assert.deepEqual(
    calls.map((c) => [c.op, c.points.length]),
    [
      ["fill", 8],
      ["fill", 8],
      ["stroke", 8],
    ]
  );
});

test("an ellipse fills its box", async () => {
  const { calls } = await draw(
    header(),
    noPen,
    record(R.ELLIPSE, 0, 0, 80, 20),
    EOF
  );
  assert.deepEqual(calls[0].points, [
    [80, 10],
    [40, 20],
    [0, 10],
    [40, 0],
    [80, 10],
  ]);
});

const text = (value, x, y) => {
  const chars = Buffer.alloc(Math.ceil(value.length / 2) * 4);
  chars.write(value, "utf16le");
  const fields = [
    0,
    0,
    0,
    0,
    1,
    0,
    0,
    x,
    y,
    value.length,
    76,
    0,
    0,
    0,
    0,
    0,
    0,
  ];
  return Buffer.concat([
    words(R.EXTTEXTOUTW, 76 + chars.length, ...fields),
    chars,
  ]);
};

test("text is upright and keeps its alignment", async () => {
  const { calls } = await draw(
    header(),
    record(R.SETTEXTALIGN, 24),
    text("left", 10, 20),
    record(R.SETTEXTALIGN, 24 + 2),
    text("right", 90, 20),
    record(R.SETTEXTALIGN, 24 + 6),
    text("centre", 50, 20),
    EOF
  );
  assert.deepEqual(
    calls.map((c) => [c.text, c.at, c.upright, c.align]),
    [
      ["left", [10, 20], true, "left"],
      ["right", [90, 20], true, "right"],
      ["centre", [50, 20], true, "center"],
    ]
  );
});

const dib = (w, h, { claim = [w, h], src = [0, 0, w, h] } = {}) => {
  const pixels = [];
  // bottom row first: blue counts the rows, red the columns
  for (let y = 0; y < h; y += 1)
    for (let x = 0; x < w; x += 1) pixels.push((x << 16) | (h - 1 - y));
  return record(
    R.STRETCHDIBITS,
    ...[0, 0, 0, 0, 10, 5, ...src, 80, 40, 120, pixels.length * 4],
    ...[0, 0xcc0020, 20, 20, 40, claim[0], claim[1], (32 << 16) | 1],
    ...new Array(6).fill(0),
    ...pixels
  );
};

test("a 32-bit bitmap is opaque and the source rectangle is kept", async () => {
  const { calls } = await draw(header(), dib(3, 2, { src: [1, 0, 2, 1] }), EOF);
  assert.deepEqual(calls, [
    {
      op: "image",
      from: [10, 5],
      to: [30, 25],
      data: [1, 0, 1, 255, 2, 0, 1, 255],
    },
  ]);
});

test("restoring brings back the state that was saved", async () => {
  const brush = (id, c) => record(R.CREATEBRUSHINDIRECT, id, 0, c, 0);
  const box = record(R.RECTANGLE, 10, 5, 30, 25);
  const { calls } = await draw(
    header(),
    noPen,
    brush(1, 0x0000ff),
    brush(2, 0x00ff00),
    record(R.SELECTOBJECT, 1),
    record(R.SAVEDC),
    record(R.SAVEDC),
    record(R.SAVEDC),
    record(R.SELECTOBJECT, 2),
    box,
    record(R.RESTOREDC, -2),
    box,
    record(R.RESTOREDC, -1),
    record(R.RESTOREDC, -1),
    box,
    EOF
  );
  assert.deepEqual(
    calls.map((c) => c.color),
    ["rgba(0,255,0,1)", "rgba(255,0,0,1)", "rgba(255,0,0,1)"]
  );
});

const drawsBox = async (...records) => {
  const { calls } = await draw(
    header(),
    noPen,
    record(R.RECTANGLE, 10, 5, 30, 25),
    ...records
  );
  return calls.length;
};

test("a record without a valid size ends the picture", async () => {
  assert.equal(await drawsBox(), 1, "no EOF record");
  for (const size of [0, 4, 7, 0x7ffffff0, 0xffffffff])
    assert.equal(await drawsBox(words(R.COMMENT, size)), 1, `size ${size}`);
});

test("counts are limited by the bytes of their record", async () => {
  const huge = 0xfffffff0;
  await drawsBox(
    record(R.POLYGON, 0, 0, 0, 0, huge, 1, 1, 5, 5),
    record(R.POLYPOLYGON, 0, 0, 0, 0, huge, huge, huge),
    record(R.POLYPOLYGON, 0, 0, 0, 0, 1, huge, huge, 1, 1),
    record(R.EXTTEXTOUTW, 0, 0, 0, 0, 1, 0, 0, 0, 0, huge, 76),
    dib(1, 1, { claim: [60000, 60000] }),
    dib(1, 1, { claim: [0x7fffffff, 0x7fffffff] }),
    record(R.RESTOREDC, -5),
    record(R.RESTOREDC, -0x7fffffff),
    record(R.SELECTOBJECT, 77),
    record(R.SELECTOBJECT, 0x80000001),
    record(R.DELETEOBJECT, 77),
    EOF
  );
});

test("a page of any claimed size gets a canvas browsers can make", async () => {
  const { canvas } = await draw(header(0, 0, 0x7fffffff, 0x7fffffff), EOF);
  assert.ok(canvas.width * canvas.height <= 4096 * 4096);
  assert.ok(canvas.width > 0);
});

test("many saved states with a long path take little time", async () => {
  const points = [];
  for (let i = 0; i < 20000; i += 1) points.push(i, i % 50);
  const save = record(R.SAVEDC);
  await draw(
    header(),
    record(R.BEGINPATH),
    record(R.POLYLINE, 0, 0, 0, 0, 20000, ...points),
    ...new Array(20000).fill(save),
    ...new Array(20000).fill(record(R.RESTOREDC, -1)),
    EOF
  );
});

test("fonts with an unfinished name are read inside their record", async () => {
  const font = record(
    R.EXTCREATEFONTINDIRECTW,
    1,
    ...new Array(80).fill(0x410041)
  );
  await draw(header(), ...new Array(20000).fill(font), EOF);
});

test("without a document (a worker, a server) the picture is SVG", async () => {
  delete globalThis.document;
  const emf = Buffer.concat([
    header(),
    ...redBrush,
    noPen,
    record(R.RECTANGLE, 10, 5, 30, 25),
    text("a<b&c", 10, 20),
    dib(2, 1),
    EOF,
  ]);
  const drawing = "http://schemas.openxmlformats.org/drawingml/2006";
  const rel =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const zip = await JSZip.loadAsync(await book(emf));
  const add = async (path, find, insert) =>
    zip.file(
      path,
      (await zip.file(path).async("string")).replace(find, insert + find)
    );
  await add(
    "xl/worksheets/sheet1.xml",
    "</worksheet>",
    `<drawing xmlns:r="${rel}" r:id="rId1"/>`
  );
  const rels = (type, target) =>
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/${type}" Target="${target}"/></Relationships>`;
  zip.file(
    "xl/worksheets/_rels/sheet1.xml.rels",
    rels("drawing", "../drawings/drawing1.xml")
  );
  zip.file(
    "xl/drawings/_rels/drawing1.xml.rels",
    rels("image", "../media/image1.emf")
  );
  zip.file(
    "xl/drawings/drawing1.xml",
    `<xdr:wsDr xmlns:xdr="${drawing}/spreadsheetDrawing" xmlns:a="${drawing}/main"><xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="952500" cy="476250"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="P"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="${rel}" r:embed="rId1"/></xdr:blipFill><xdr:spPr/></xdr:pic><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>`
  );
  const { sheets } = await importXlsx(
    await zip.generateAsync({ type: "nodebuffer" })
  );
  const { src } = sheets[0].images[0];
  const [mime, data] = src.split(",");
  assert.equal(mime, "data:image/svg+xml;base64");
  const svg = Buffer.from(data, "base64").toString();
  assert.match(svg, /^<svg [^>]*width="100" height="50"/);
  assert.match(svg, /d="M10 5L30 5L30 25L10 25Z" fill="rgba\(255,0,0,1\)"/);
  assert.match(svg, />a&lt;b&amp;c<\/text>/);
  assert.match(svg, /<image [^>]*href="data:image\/bmp;base64,/);
});

const IDENTITY = [0x3f800000, 0, 0, 0x3f800000, 0, 0];
const INFO = 40;
/** Header, colour table and pixels of a bitmap: one block of bytes. */
const bitmap = (w, h, depth, pixels, { table = [], compression = 0 } = {}) => ({
  info: words(
    INFO,
    w,
    h,
    (depth << 16) | 1,
    compression,
    0,
    0,
    0,
    0,
    0,
    ...table
  ),
  bits: Buffer.from(pixels),
});
/** The bitmaps behind the fixed part of a record: their offsets, their bytes. */
const attach = (start, bitmaps) => {
  let at = start;
  const places = bitmaps.map(({ info, bits }) => {
    const place = [at, info.length, at + info.length, bits.length];
    at += info.length + bits.length;
    return place;
  });
  const bytes = Buffer.concat(bitmaps.flatMap((b) => [b.info, b.bits]));
  const pad = Buffer.alloc((4 - (bytes.length % 4)) % 4);
  return { places, bytes: Buffer.concat([bytes, pad]) };
};
const withBytes = (type, fields, bytes) =>
  Buffer.concat([
    words(type, 8 + fields.length * 4 + bytes.length, ...fields),
    bytes,
  ]);
const BOUNDS = [0, 0, 0, 0];
const TO = [10, 5, 20, 20];
const SRCCOPY = 0xcc0020;
const blt = (type, { info, bits }, how, { to = TO, src, usage = 0 } = {}) => {
  const [x, y, w, h] = src;
  const { places, bytes } = attach(108, [{ info, bits }]);
  const fields = [...BOUNDS, ...to, how, x, y, ...IDENTITY, 0, usage];
  return withBytes(type, [...fields, ...places[0], w, h], bytes);
};
const images = (calls) => calls.filter((c) => c.op === "image");
const PLACE = { op: "image", from: [10, 5], to: [30, 25] };
// blue, green, red, unused
const BLUE_RED = [255, 0, 0, 0, 0, 0, 255, 0];

test("STRETCHBLT counts rows from the top", async () => {
  // bottom row blue, top row red
  const picture = bitmap(1, 2, 32, BLUE_RED);
  const { calls } = await draw(
    header(),
    blt(R.STRETCHBLT, picture, SRCCOPY, { src: [0, 0, 1, 1] }),
    EOF
  );
  assert.deepEqual(calls, [{ ...PLACE, data: [255, 0, 0, 255] }]);
});

test("a source outside of the bitmap leaves its place empty", async () => {
  const { calls } = await draw(
    header(),
    blt(R.STRETCHBLT, bitmap(1, 1, 32, [0, 0, 255, 0]), SRCCOPY, {
      src: [0, 0, 2, 2],
    }),
    EOF
  );
  assert.deepEqual(calls, [
    { op: "image", from: [10, 5], to: [20, 15], data: [255, 0, 0, 255] },
  ]);
});

test("bitmaps of every depth are read", async () => {
  const table = [0x0000ff, 0x00ff00]; // blue, green
  const cases = [
    [bitmap(2, 1, 1, [0x40, 0, 0, 0], { table }), "blue green"],
    [bitmap(2, 1, 4, [0x10, 0, 0, 0], { table }), "green blue"],
    [bitmap(2, 1, 8, [1, 0, 0, 0], { table }), "green blue"],
    // five bits each
    [bitmap(2, 1, 16, [0xe0, 0x03, 0x1f, 0x00]), "green blue"],
    // six bits of green
    [
      bitmap(2, 1, 16, [0xe0, 0x07, 0x1f, 0x00], {
        compression: 3,
        table: [0xf800, 0x7e0, 0x1f],
      }),
      "green blue",
    ],
    [bitmap(2, 1, 24, [0, 255, 0, 255, 0, 0, 0, 0]), "green blue"],
    // run lengths: two single runs; an absolute run
    [
      bitmap(2, 1, 8, [1, 1, 1, 0, 0, 1], { compression: 1, table }),
      "green blue",
    ],
    [bitmap(2, 1, 4, [2, 0x10, 0, 1], { compression: 2, table }), "green blue"],
  ];
  const colours = { "0,255,0,255": "green", "0,0,255,255": "blue" };
  for (const [picture, expected] of cases) {
    const { calls } = await draw(
      header(),
      blt(R.STRETCHBLT, picture, SRCCOPY, { src: [0, 0, 2, 1] }),
      EOF
    );
    const { data } = calls[0];
    assert.equal(
      [data.slice(0, 4), data.slice(4)].map((c) => colours[c]).join(" "),
      expected
    );
  }
});

test("an icon is its mask, then its colours", async () => {
  // left pixel transparent: white in the mask, black in the colours
  const mask = bitmap(2, 1, 1, [0x80, 0, 0, 0], { table: [0, 0xffffff] });
  const colours = bitmap(2, 1, 32, [0, 0, 0, 0, 0, 0, 255, 0]);
  for (const second of [0x660046, 0xee0086]) {
    const src = { src: [0, 0, 2, 1] };
    const { calls } = await draw(
      header(),
      blt(R.STRETCHBLT, mask, 0x8800c6, src),
      blt(R.STRETCHBLT, colours, second, src),
      EOF
    );
    assert.deepEqual(
      calls.map((c) => c.data),
      [[0, 0, 0, 0, 255, 0, 0, 255]]
    );
  }
  const alone = await draw(
    header(),
    noPen,
    blt(R.STRETCHBLT, mask, 0x8800c6, { src: [0, 0, 2, 1] }),
    record(R.RECTANGLE, 0, 0, 9, 9),
    EOF
  );
  assert.deepEqual(alone.calls[0].data, [0, 0, 0, 0, 0, 0, 0, 255]);
});

test("BITBLT without a bitmap fills with the brush", async () => {
  const fill = (rop) =>
    record(R.BITBLT, ...BOUNDS, ...TO, rop, ...new Array(14).fill(0));
  const { calls } = await draw(
    header(),
    ...redBrush,
    fill(0xf00021),
    fill(0x000042),
    fill(0xff0062),
    fill(0xaa0029),
    EOF
  );
  assert.deepEqual(
    calls.map((c) => [c.op, c.points, c.color]),
    ["255,0,0", "0,0,0", "255,255,255"].map((c) => [
      "fill",
      BOX,
      `rgba(${c},1)`,
    ])
  );
});

test("ALPHABLEND takes the opacity of pixels and of the whole", async () => {
  // red of half opacity, stored multiplied; nothing at all
  const picture = bitmap(2, 1, 32, [0, 0, 128, 128, 0, 0, 0, 0]);
  const src = { src: [0, 0, 2, 1] };
  const { calls } = await draw(
    header(),
    blt(R.ALPHABLEND, picture, 0x01ff0000, src),
    blt(R.ALPHABLEND, picture, 0x00800000, src),
    EOF
  );
  assert.deepEqual(
    calls.map((c) => c.data),
    [
      [255, 0, 0, 128, 0, 0, 0, 0],
      [128, 0, 0, 128, 0, 0, 0, 128],
    ]
  );
});

test("TRANSPARENTBLT leaves one colour out", async () => {
  const { calls } = await draw(
    header(),
    blt(R.TRANSPARENTBLT, bitmap(2, 1, 32, BLUE_RED), 0xff0000, {
      src: [0, 0, 2, 1],
    }),
    EOF
  );
  assert.deepEqual(calls[0].data, [0, 0, 0, 0, 255, 0, 0, 255]);
});

test("MASKBLT and PLGBLT draw where their mask is set", async () => {
  const picture = bitmap(2, 1, 32, BLUE_RED);
  const mask = bitmap(2, 1, 1, [0x40, 0, 0, 0], { table: [0, 0xffffff] });
  const blits = attach(128, [picture, mask]);
  const maskblt = withBytes(
    R.MASKBLT,
    [
      ...[...BOUNDS, 10, 5, 2, 1, 0xaacc0020, 0, 0, ...IDENTITY, 0, 0],
      ...[...blits.places[0], 0, 0, 0, ...blits.places[1]],
    ],
    blits.bytes
  );
  const slanted = attach(140, [picture, mask]);
  const plgblt = withBytes(
    R.PLGBLT,
    [
      ...[...BOUNDS, 10, 5, 30, 5, 10, 25, 0, 0, 2, 1, ...IDENTITY, 0, 0],
      ...[...slanted.places[0], 0, 0, 0, ...slanted.places[1]],
    ],
    slanted.bytes
  );
  const { calls } = await draw(header(), maskblt, plgblt, EOF);
  const data = [0, 0, 0, 0, 255, 0, 0, 255];
  assert.deepEqual(calls, [
    { op: "image", from: [10, 5], to: [12, 6], data },
    { ...PLACE, data },
  ]);
});

test("SETDIBITSTODEVICE keeps the size in pixels", async () => {
  const picture = bitmap(2, 1, 32, BLUE_RED);
  const { places, bytes } = attach(76, [picture]);
  const { calls } = await draw(
    header(),
    record(R.SETMAPMODE, 8),
    record(R.SETWINDOWEXTEX, 1000, 500),
    record(R.SETVIEWPORTEXTEX, 100, 50),
    withBytes(
      R.SETDIBITSTODEVICE,
      [...BOUNDS, 100, 50, 0, 0, 2, 1, ...places[0], 0, 0, 1],
      bytes
    ),
    EOF
  );
  assert.deepEqual(calls, [
    {
      op: "image",
      from: [10, 5],
      to: [12, 6],
      data: [0, 0, 255, 255, 255, 0, 0, 255],
    },
  ]);
});

test("colours are taken from the selected palette", async () => {
  const picture = bitmap(1, 1, 8, [1, 0, 0, 0], { table: [0x00010000] });
  const { calls } = await draw(
    header(),
    record(R.CREATEPALETTE, 1, (2 << 16) | 0x300, 0x00ff00, 0x0000ff),
    record(R.SELECTPALETTE, 1),
    blt(R.STRETCHBLT, picture, SRCCOPY, { src: [0, 0, 1, 1], usage: 1 }),
    EOF
  );
  assert.deepEqual(calls[0].data, [255, 0, 0, 255]);
});

test("many large bitmaps in small records take little memory", async () => {
  const large = bitmap(3000, 3000, 8, [0, 1], { compression: 1, table: [0] });
  const one = blt(R.STRETCHBLT, large, SRCCOPY, { src: [0, 0, 3000, 3000] });
  const { calls } = await draw(header(), ...new Array(200).fill(one), EOF);
  assert.equal(calls.length, 1);
});

test("what is drawn stays inside of the clipping", async () => {
  const rect = record(R.RECTANGLE, 0, 0, 100, 50);
  const region = (mode, ...boxes) =>
    record(
      R.EXTSELECTCLIPRGN,
      ...(boxes.length
        ? [32 + boxes.length * 16, mode, 32, 1, boxes.length, 0, 0, 0, 0, 0]
        : [0, mode]),
      ...boxes.flat()
    );
  const { calls } = await draw(
    header(),
    noPen,
    record(R.SAVEDC),
    record(R.INTERSECTCLIPRECT, 10, 5, 30, 25),
    rect,
    record(R.EXCLUDECLIPRECT, 15, 10, 20, 15),
    rect,
    record(R.RESTOREDC, -1),
    rect,
    region(5, [10, 5, 30, 25], [40, 5, 50, 25]),
    rect,
    region(5),
    rect,
    EOF
  );
  assert.deepEqual(
    calls.map((c) => [c.op, c.points.length]),
    [
      ["clip", 4],
      ["fill", 4],
      ["clip", 4],
      ["clip", 8],
      ["fill", 4],
      ["fill", 4],
      ["clip", 8],
      ["fill", 4],
      ["fill", 4],
    ]
  );
  assert.deepEqual(calls[0].points, BOX);
});

test("clipping with long paths takes little time", async () => {
  const points = [];
  for (let i = 0; i < 20000; i += 1) points.push(i, i % 50);
  const turn = [
    record(R.SAVEDC),
    record(R.INTERSECTCLIPRECT, 0, 0, 9, 9),
    record(R.RECTANGLE, 0, 0, 9, 9),
    record(R.RESTOREDC, -1),
    record(R.RECTANGLE, 0, 0, 9, 9),
  ];
  await draw(
    header(),
    record(R.BEGINPATH),
    record(R.POLYLINE, 0, 0, 0, 0, 20000, ...points),
    record(R.ENDPATH),
    record(67, 5),
    ...new Array(4000).fill(turn).flat(),
    EOF
  );
});

test("arcs run counterclockwise unless told otherwise", async () => {
  // from the right to the top of a circle around 50, 25
  const arc = (type) => record(type, 40, 15, 60, 35, 60, 25, 50, 15);
  const { calls } = await draw(
    header(),
    arc(R.ARC),
    record(R.SETARCDIRECTION, 2),
    arc(R.ARC),
    arc(R.PIE),
    record(R.MOVETOEX, 50, 25),
    record(R.ANGLEARC, 50, 25, 10, 0, 0x42b40000),
    EOF
  );
  const points = calls.map((c) => c.points);
  assert.deepEqual(points[0], [
    [60, 25],
    [50, 15],
  ]);
  const long = [
    [60, 25],
    [50, 35],
    [40, 25],
    [50, 15],
  ];
  assert.deepEqual(points[1], long);
  assert.deepEqual(points[2], [...long, [50, 25]]);
  assert.deepEqual(points.at(-1), [
    [50, 25],
    [60, 25],
    [50, 15],
  ]);
});

test("a rectangle has round corners", async () => {
  const { calls } = await draw(
    header(),
    noPen,
    record(R.ROUNDRECT, 10, 5, 30, 25, 8, 4),
    EOF
  );
  assert.deepEqual(calls[0].points, [
    [26, 5],
    [30, 7],
    [30, 23],
    [26, 25],
    [14, 25],
    [10, 23],
    [10, 7],
    [14, 5],
  ]);
});

test("thin pens are dashed, wide ones of the same kind are not", async () => {
  const pen = (width) => [
    record(R.CREATEPEN, 1, 1, width, 0, RED),
    record(R.SELECTOBJECT, 1),
    record(R.LINETO, 9, 9),
  ];
  const { calls } = await draw(header(), ...pen(0), ...pen(5), EOF);
  assert.deepEqual(
    calls.map((c) => c.dash),
    [[3, 1], []]
  );
});

test("hatched and patterned brushes fill with their tile", async () => {
  const mono = bitmap(1, 1, 1, [0, 0, 0, 0], { table: [0, 0xffffff] });
  const { places, bytes } = attach(32, [mono]);
  const { calls } = await draw(
    header(),
    noPen,
    record(R.SETBKMODE, 1),
    record(R.CREATEBRUSHINDIRECT, 1, 2, RED, 0),
    record(R.SELECTOBJECT, 1),
    record(R.RECTANGLE, 0, 0, 9, 9),
    record(R.SETTEXTCOLOR, 0x00ff00),
    withBytes(R.CREATEMONOBRUSH, [2, 0, ...places[0]], bytes),
    record(R.SELECTOBJECT, 2),
    record(R.RECTANGLE, 0, 0, 9, 9),
    EOF
  );
  const { tile } = calls[0].color;
  assert.equal(tile.length, 8 * 8 * 4);
  // one row of the eight
  assert.equal(tile.filter((v) => v === 255).length, 16);
  assert.deepEqual(calls[1].color.tile, [0, 255, 0, 255]);
});

test("a gradient runs across its box", async () => {
  const gradient = (mode) =>
    record(
      R.GRADIENTFILL,
      ...[...BOUNDS, 2, 1, mode, 10, 5, 0xff00, 0, 30, 25, 0, 0xff00, 0, 1]
    );
  const { calls } = await draw(header(), gradient(0), gradient(1), EOF);
  assert.deepEqual(calls[0].points, BOX);
  assert.deepEqual(
    calls.map((c) => c.color.line),
    [
      [10, 5, 30, 5],
      [10, 5, 10, 25],
    ]
  );
  assert.deepEqual(calls[0].color.stops, [
    [0, "rgba(254,0,0,1)"],
    [1, "rgba(0,0,254,1)"],
  ]);
});

test("text has its font, its background and 8-bit letters", async () => {
  const font = (weight, italic) => {
    const name = Buffer.alloc(64);
    name.write("Calibri", "utf16le");
    return withBytes(
      R.EXTCREATEFONTINDIRECTW,
      [1, -12, 0, 0, 0, weight, italic, 0],
      name
    );
  };
  const letters = Buffer.from([0x80, 0x41, 0, 0]);
  const spacing = words(8, 8);
  const { calls } = await draw(
    header(),
    font(700, 1),
    record(R.SELECTOBJECT, 1),
    record(R.SETTEXTALIGN, 0),
    record(R.SETBKCOLOR, 0x00ff00),
    withBytes(
      R.EXTTEXTOUTA,
      [...BOUNDS, 1, 0, 0, 10, 5, 2, 76, 0, 0, 0, 0, 0, 80],
      Buffer.concat([letters, spacing])
    ),
    EOF
  );
  assert.equal(calls[0].color, "rgba(0,255,0,1)");
  assert.deepEqual(calls[0].points, [
    [10, 5],
    [26, 5],
    [26, 17],
    [10, 17],
  ]);
  assert.equal(calls[1].text, "€A");
  assert.equal(calls[1].font, 'italic bold 12px "Calibri", sans-serif');
});
