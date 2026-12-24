// Windows metafiles ([MS-WMF]) in imported workbooks, and files whose records
// lie about their sizes.
import assert from "node:assert/strict";
import { test } from "node:test";
import { drawFile } from "./metafiles.mjs";

const W = {
  SAVEDC: 0x001e,
  SETBKMODE: 0x0102,
  SETMAPMODE: 0x0103,
  SETTEXTALIGN: 0x012e,
  RESTOREDC: 0x0127,
  SELECTCLIPREGION: 0x012c,
  SELECTOBJECT: 0x012d,
  DELETEOBJECT: 0x01f0,
  DIBCREATEPATTERNBRUSH: 0x0142,
  SETTEXTCOLOR: 0x0209,
  SETWINDOWORG: 0x020b,
  SETWINDOWEXT: 0x020c,
  LINETO: 0x0213,
  MOVETO: 0x0214,
  FILLREGION: 0x0228,
  CREATEPENINDIRECT: 0x02fa,
  CREATEFONTINDIRECT: 0x02fb,
  CREATEBRUSHINDIRECT: 0x02fc,
  POLYGON: 0x0324,
  POLYLINE: 0x0325,
  INTERSECTCLIPRECT: 0x0416,
  ELLIPSE: 0x0418,
  RECTANGLE: 0x041b,
  TEXTOUT: 0x0521,
  POLYPOLYGON: 0x0538,
  ESCAPE: 0x0626,
  PATBLT: 0x061d,
  CREATEREGION: 0x06ff,
  ARC: 0x0817,
  BITBLT: 0x0922,
  DIBBITBLT: 0x0940,
  EXTTEXTOUT: 0x0a32,
  SETDIBTODEV: 0x0d33,
  STRETCHDIB: 0x0f43,
};

const i16 = (...values) => {
  const out = Buffer.alloc(values.length * 2);
  values.forEach((v, i) => out.writeUInt16LE(v & 0xffff, i * 2));
  return out;
};
const i32 = (...values) => {
  const out = Buffer.alloc(values.length * 4);
  values.forEach((v, i) => out.writeUInt32LE(v >>> 0, i * 4));
  return out;
};
/** Numbers are 16-bit parameters, in the order of the file. */
const rec = (type, ...data) => {
  const body = Buffer.concat(
    data.map((d) => (typeof d === "number" ? i16(d) : d))
  );
  const even = Buffer.concat([body, Buffer.alloc(body.length & 1)]);
  return Buffer.concat([i32(3 + even.length / 2), i16(type), even]);
};
const EOF = rec(0);
/** 1440 units an inch: 1500 by 750 units are 100 by 50 pixels. */
const placeable = (l = 0, t = 0, r = 1500, b = 750) =>
  Buffer.concat([i32(0x9ac6cdd7), i16(0, l, t, r, b, 1440, 0, 0, 0)]);
const HEADER = i16(1, 9, 0x300, 0, 0, 10, 0, 0, 0);
const draw = (...records) =>
  drawFile(Buffer.concat([placeable(), HEADER, ...records, EOF]), "wmf");
const plain = (...records) =>
  drawFile(Buffer.concat([HEADER, ...records, EOF]), "wmf");

const RED = i32(0x0000ff);
const BLUE = i32(0xff0000);
const brush = (color, style = 0) => rec(W.CREATEBRUSHINDIRECT, style, color, 0);
const pen = (style, width = 0) =>
  rec(W.CREATEPENINDIRECT, style, width, 0, i32(0));
const select = (index) => rec(W.SELECTOBJECT, index);
/** Corners come from the last to the first. */
const rectangle = (l, t, r, b) => rec(W.RECTANGLE, b, r, t, l);
const noPen = [pen(5), select(0)];
const BOX = [
  [10, 5],
  [30, 5],
  [30, 25],
  [10, 25],
];
const fills = (calls) => calls.filter((c) => c.op === "fill");

test("a placeable metafile has the size of its header", async () => {
  const { canvas, calls } = await draw(
    ...noPen,
    brush(RED),
    select(1),
    rectangle(150, 75, 450, 375)
  );
  assert.deepEqual([canvas.width, canvas.height], [100, 50]);
  assert.deepEqual(calls, [
    { op: "fill", points: BOX, rule: "evenodd", color: "rgba(255,0,0,1)" },
  ]);
});

test("the window of the file fills the page", async () => {
  const { calls } = await draw(
    rec(W.SETMAPMODE, 8),
    rec(W.SETWINDOWORG, 50, 100),
    rec(W.SETWINDOWEXT, 500, 1000),
    ...noPen,
    rectangle(200, 100, 400, 300)
  );
  assert.deepEqual(calls[0].points, BOX);
});

test("without a header the page is the window, or what is drawn", async () => {
  const window = await plain(
    rec(W.SETWINDOWEXT, 50, 100),
    ...noPen,
    rectangle(10, 5, 30, 25)
  );
  assert.deepEqual([window.canvas.width, window.canvas.height], [100, 50]);
  assert.deepEqual(window.calls[0].points, BOX);
  // MM_LOENGLISH: a hundredth of an inch, upwards
  const metric = await plain(
    rec(W.SETMAPMODE, 4),
    ...noPen,
    rectangle(0, 100, 100, 0),
    rectangle(0, 100, 50, 50)
  );
  assert.deepEqual([metric.canvas.width, metric.canvas.height], [96, 96]);
  assert.deepEqual(metric.calls[1].points, [
    [0, 0],
    [48, 0],
    [48, 48],
    [0, 48],
  ]);
});

test("objects take the lowest free place", async () => {
  const { calls } = await draw(
    ...noPen,
    brush(RED),
    brush(BLUE),
    rec(W.DELETEOBJECT, 1),
    // a record that is too short has a place too
    rec(W.CREATEBRUSHINDIRECT),
    brush(i32(0x00ff00)),
    select(2),
    rectangle(0, 0, 150, 150),
    select(3),
    rectangle(0, 0, 150, 150)
  );
  assert.deepEqual(
    calls.map((c) => c.color),
    ["rgba(0,0,255,1)", "rgba(0,255,0,1)"]
  );
});

test("states are restored by their number or counted back", async () => {
  const { calls } = await draw(
    ...noPen,
    brush(RED),
    brush(BLUE),
    select(1),
    rec(W.SAVEDC),
    select(2),
    rec(W.SETWINDOWEXT, 75, 150),
    rec(W.SAVEDC),
    rec(W.RESTOREDC, 1),
    rectangle(150, 75, 450, 375),
    rec(W.SAVEDC),
    select(2),
    rec(W.RESTOREDC, -1),
    rectangle(150, 75, 450, 375)
  );
  calls.forEach((c) => {
    assert.equal(c.color, "rgba(255,0,0,1)");
    assert.deepEqual(c.points, BOX);
  });
  assert.equal(calls.length, 2);
});

test("lines, polygons and arcs", async () => {
  const square = (a, b) => [a, a, b, a, b, b, a, b];
  const { calls } = await draw(
    rec(W.MOVETO, 75, 150),
    rec(W.LINETO, 75, 450),
    rec(W.POLYLINE, 3, 0, 0, 150, 0, 150, 150),
    ...noPen,
    rec(W.POLYGON, 4, 150, 75, 450, 75, 450, 375, 150, 375),
    rec(W.POLYPOLYGON, 2, 4, 4, ...square(0, 600), ...square(150, 450))
  );
  assert.deepEqual(calls[0].points, [
    [10, 5],
    [30, 5],
  ]);
  assert.deepEqual(calls[1].points, [
    [0, 0],
    [10, 0],
    [10, 10],
  ]);
  assert.deepEqual(calls[2].points, BOX);
  assert.equal(calls[3].points.length, 8);
  // counterclockwise, from the right to the top of a circle
  const arc = await draw(
    rec(W.ARC, ...[75, 450, 225, 600], ...[375, 600, 75, 300])
  );
  const { points } = arc.calls[0];
  assert.deepEqual(points[0], [40, 15]);
  assert.deepEqual(points.at(-1), [30, 5]);
});

const font = (name, charset, height = -180, turn = 0) =>
  rec(
    W.CREATEFONTINDIRECT,
    ...[height, 0, turn, 0, 700],
    Buffer.from([1, 0, 0, charset, 0, 0, 0, 0]),
    Buffer.from(name.padEnd(32, "\0"), "latin1")
  );

test("text has its font, its character set and its place", async () => {
  const at = (bytes) =>
    rec(
      W.TEXTOUT,
      bytes.length,
      Buffer.from(bytes),
      ...(bytes.length & 1 ? [Buffer.alloc(1)] : []),
      300,
      150
    );
  const { calls } = await draw(
    rec(W.SETBKMODE, 1),
    rec(W.SETTEXTALIGN, 24),
    font("Arial", 238),
    select(0),
    at([0xe8, 0xf8, 0x61]),
    font("Symbol", 2),
    select(1),
    at([0x61, 0xf2]),
    font("Arial", 255),
    select(2),
    at([0x80, 0xe1]),
    rec(W.EXTTEXTOUT, 300, 150, 2, 0, Buffer.from("ab"), 90, 90)
  );
  assert.deepEqual(
    calls.map((c) => c.text),
    ["čřa", "α∫", "Çß", "ab"]
  );
  calls.forEach((c) => assert.deepEqual(c.at, [10, 20]));
  assert.equal(calls[0].font, 'italic bold 180px "Arial", sans-serif');
  // a filled box behind the text
  const boxed = await draw(
    rec(W.EXTTEXTOUT, 75, 150, 1, 2, ...[150, 75, 450, 375], Buffer.from("a\0"))
  );
  assert.deepEqual(boxed.calls[0].points, BOX);
  assert.equal(boxed.calls[0].color, "rgba(255,255,255,1)");
  assert.equal(boxed.calls[1].text, "a");
});

/** Two by one pixels of 24 bits: red, blue. */
const dib = Buffer.concat([
  i32(40, 2, 1),
  i16(1, 24),
  i32(0, 0, 0, 0, 0, 0),
  Buffer.from([0, 0, 255, 255, 0, 0, 0, 0]),
]);
const PIXELS = [255, 0, 0, 255, 0, 0, 255, 255];
const SRCCOPY = i32(0x00cc0020);

test("bitmaps lie in their boxes", async () => {
  const to = [300, 300, 75, 150];
  const { calls } = await draw(
    rec(W.STRETCHDIB, SRCCOPY, 0, ...[1, 2, 0, 0], ...to, dib),
    rec(W.SETDIBTODEV, 0, 1, 0, ...[0, 0], ...[1, 2], ...[75, 150], dib),
    rec(W.DIBBITBLT, SRCCOPY, ...[0, 0], ...[1, 2, 75, 150], dib),
    // two pixels of one bit: the colours of the background and the text
    rec(W.SETTEXTCOLOR, RED),
    rec(
      W.BITBLT,
      SRCCOPY,
      ...[0, 0, 1, 2, 75, 150],
      ...[0, 2, 1, 2],
      Buffer.from([1, 1, 0x80, 0])
    )
  );
  assert.deepEqual(calls[0], {
    op: "image",
    from: [10, 5],
    to: [30, 25],
    data: PIXELS,
  });
  calls.slice(1).forEach((c) => assert.deepEqual(c.from, [10, 5]));
  assert.deepEqual(calls[1].data, PIXELS);
  assert.deepEqual(calls[2].data, PIXELS);
  assert.deepEqual(calls[3].data, [255, 255, 255, 255, 255, 0, 0, 255]);
});

test("brushes of patterns, and boxes painted with a brush", async () => {
  const { calls } = await draw(
    ...noPen,
    rec(W.DIBCREATEPATTERNBRUSH, 5, 0, dib),
    select(1),
    rectangle(0, 0, 150, 150),
    brush(RED),
    select(2),
    rec(W.PATBLT, i32(0x00f00021), ...[300, 300, 75, 150])
  );
  assert.deepEqual(calls[0].color.tile, PIXELS);
  assert.deepEqual(calls[1].points, BOX);
  assert.equal(calls[1].color, "rgba(255,0,0,1)");
});

test("clipping by boxes and regions", async () => {
  // one scan with two spans
  const region = rec(
    W.CREATEREGION,
    ...[0, 6, 0, 0, 0, 1, 4, 0, 0, 0, 0],
    ...[4, 75, 375, 150, 450, 600, 750, 4]
  );
  const { calls } = await draw(
    ...noPen,
    region,
    brush(RED),
    rec(W.FILLREGION, 1, 2),
    rec(W.SAVEDC),
    rec(W.INTERSECTCLIPRECT, 375, 450, 75, 150),
    rectangle(0, 0, 1500, 750),
    rec(W.RESTOREDC, -1),
    rec(W.SELECTCLIPREGION, 1),
    rectangle(0, 0, 1500, 750)
  );
  assert.deepEqual(calls[0].points.slice(0, 4), BOX);
  assert.equal(calls[0].points.length, 8);
  const clips = calls.filter((c) => c.op === "clip");
  assert.deepEqual(clips[0].points, BOX);
  assert.deepEqual(clips[1].points, calls[0].points);
});

test("an enhanced metafile inside is drawn instead", async () => {
  const emf = Buffer.concat([
    i32(1, 88, 0, 0, 40, 20, 0, 0, 0, 0, 0x464d4520, ...new Array(11).fill(0)),
    i32(43, 24, 5, 5, 20, 10),
    i32(14, 20, 0, 0, 20),
  ]);
  const half = 60;
  const chunk = (from, to) =>
    rec(
      W.ESCAPE,
      15,
      34 + to - from,
      i32(0x43464d57, 1, 0x10000),
      0,
      i32(0, 2, to - from, emf.length - to, emf.length),
      emf.subarray(from, to)
    );
  const both = await draw(
    rectangle(0, 0, 150, 150),
    chunk(0, half),
    chunk(half, emf.length)
  );
  assert.deepEqual([both.canvas.width, both.canvas.height], [40, 20]);
  assert.deepEqual(both.calls[0].points[0], [5, 5]);
  // a part is missing: the records of the old one
  const part = await draw(rectangle(0, 0, 150, 150), chunk(0, half));
  assert.deepEqual([part.canvas.width, part.canvas.height], [100, 50]);
  assert.equal(fills(part.calls).length, 1);
});

test("sizes that lie are read inside their records", async () => {
  const cases = [
    [Buffer.from([1])],
    [Buffer.concat([i32(0), i16(W.RECTANGLE)])],
    [Buffer.concat([i32(0xffffffff), i16(W.RECTANGLE)])],
    [rec(W.POLYGON, 0xffff, 1, 1)],
    [rec(W.POLYPOLYGON, 0xffff, 1, 1)],
    [rec(W.POLYPOLYGON, 2, 0xffff, 0xffff, 1, 1)],
    [rec(W.TEXTOUT, 0x7fff, 1, 1)],
    [rec(W.TEXTOUT, -5, 1, 1)],
    [rec(W.EXTTEXTOUT, 1, 1, 0x7fff, 2, 1)],
    [rec(W.CREATEREGION, 0, 6, 0, 0, 0, 0x7fff, 4, 0, 0, 0, 0, 0xffff, 1)],
    [
      rec(
        W.STRETCHDIB,
        SRCCOPY,
        0,
        1,
        1,
        0,
        0,
        1,
        1,
        0,
        0,
        dib.subarray(0, 41)
      ),
    ],
    [
      rec(
        W.STRETCHDIB,
        SRCCOPY,
        0,
        1,
        1,
        0,
        0,
        1,
        1,
        0,
        0,
        i32(0xffffffff, 1, 1, 1)
      ),
    ],
    [rec(W.SELECTOBJECT, 0xffff), rec(W.DELETEOBJECT, 0xffff)],
    [rec(W.RESTOREDC, 5), rec(W.RESTOREDC, -32768)],
    Object.values(W).map((type) => rec(type)),
    Object.values(W).map((type) => rec(type, ...new Array(20).fill(-1))),
  ];
  for (const records of cases) {
    const { calls } = await draw(...records);
    assert.ok(Array.isArray(calls));
  }
  await drawFile(placeable(), "wmf");
  await drawFile(Buffer.alloc(0), "wmf");
  await drawFile(Buffer.concat([placeable(5, 5, 5, 5), HEADER]), "wmf");
});

test("many objects, states and regions take little time", async () => {
  const many = (count, ...records) =>
    Buffer.concat(new Array(count).fill(Buffer.concat(records)));
  await draw(
    many(32000, brush(RED)),
    many(32000, rec(W.DELETEOBJECT, 0), brush(RED), brush(RED))
  );
  await draw(many(60000, rec(W.SAVEDC)), many(60000, rec(W.RESTOREDC, -1)));
  const spans = Array.from({ length: 20000 }, (_, i) => i);
  const { calls } = await draw(
    rec(
      W.CREATEREGION,
      0,
      6,
      0,
      0,
      0,
      1,
      20000,
      0,
      0,
      0,
      0,
      20000,
      0,
      9,
      ...spans,
      20000
    ),
    brush(RED),
    many(20000, rec(W.FILLREGION, 0, 1), rec(W.SELECTCLIPREGION, 0))
  );
  // what a file may ask for is limited by its size
  assert.ok(calls.length < 1000, String(calls.length));
});

test("a wrong suffix does no harm", async () => {
  const old = Buffer.concat([
    placeable(),
    HEADER,
    rectangle(0, 0, 150, 150),
    EOF,
  ]);
  const emf = Buffer.concat([
    i32(1, 88, 0, 0, 40, 20, 0, 0, 0, 0, 0x464d4520, ...new Array(11).fill(0)),
    i32(43, 24, 5, 5, 20, 10),
    i32(14, 20, 0, 0, 20),
  ]);
  const { canvas } = await drawFile(old, "emf");
  assert.deepEqual([canvas.width, canvas.height], [100, 50]);
  const { calls } = await drawFile(emf, "wmf");
  assert.deepEqual(calls[0].points[0], [5, 5]);
});
