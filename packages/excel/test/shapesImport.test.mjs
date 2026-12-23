// DrawingML shapes as Excel writes them: colours, anchors of rotated shapes,
// flipped and rotated groups, run formatting.
import assert from "node:assert/strict";
import { test } from "node:test";
import { configGeometry } from "@lofcz/tinysheet-core";
import { readDrawingShapes } from "../dist/index.js";
import { roundTrip, zipText } from "./helpers.mjs";

// columns of 100 px and rows of 20 px
const geo = configGeometry({}, 19, 99);
const px = (n) => n * 9525;

const cell = (tag, c, r) =>
  `<xdr:${tag}><xdr:col>${c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
const anchored = (from, to, body) =>
  `<xdr:wsDr><xdr:twoCellAnchor>${cell("from", ...from)}${cell("to", ...to)}${body}<xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`;
const xfrm = (attrs, [x, y, cx, cy], more = "") =>
  `<a:xfrm ${attrs}><a:off x="${px(x)}" y="${px(y)}"/><a:ext cx="${px(cx)}" cy="${px(cy)}"/>${more}</a:xfrm>`;
const sp = (spPr, body = "") =>
  `<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="S"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr>${spPr}</xdr:spPr>${body}</xdr:sp>`;

const box = (shape) => {
  const x = (a) => a.c * 100 + a.dx;
  const y = (a) => a.r * 20 + a.dy;
  const { from, to } = shape;
  return [x(from), y(from), x(to) - x(from), y(to) - y(from)].map(
    (n) => Math.round(n * 10) / 10
  );
};

const fillOf = (color) =>
  readDrawingShapes(
    anchored([1, 1], [2, 2], sp(`<a:solidFill>${color}</a:solidFill>`)),
    geo
  )[0].fill;

test("colour transforms give Office's colours", () => {
  const accent1 = (mods) =>
    fillOf(`<a:schemeClr val="accent1">${mods}</a:schemeClr>`).color;
  // the outline of a default shape
  assert.equal(accent1('<a:shade val="50000"/>'), "#2F528F");
  // Blue, Accent 1, Darker 25% and 50%
  assert.equal(accent1('<a:lumMod val="75000"/>'), "#2F5597");
  assert.equal(accent1('<a:lumMod val="50000"/>'), "#203864");
  // half the light of white is BC
  const black = (mods) => fillOf(`<a:srgbClr val="000000">${mods}</a:srgbClr>`);
  assert.equal(black('<a:tint val="50000"/>').color, "#BCBCBC");
  assert.equal(black('<a:tint val="50%"/>').color, "#BCBCBC");
  const red = (mods) =>
    fillOf(`<a:srgbClr val="FF0000">${mods}</a:srgbClr>`).color;
  assert.equal(red('<a:satMod val="0"/>'), "#808080");
  assert.equal(red('<a:hueOff val="7200000"/>'), "#00FF00");
  assert.equal(red("<a:comp/>"), "#00FFFF");
  assert.equal(red("<a:inv/>"), "#00FFFF");
});

test("every colour element is read", () => {
  assert.equal(fillOf('<a:sysClr val="window"/>').color, "#FFFFFF");
  assert.equal(
    fillOf('<a:sysClr val="windowText" lastClr="112233"/>').color,
    "#112233"
  );
  assert.equal(fillOf('<a:prstClr val="cornflowerBlue"/>').color, "#6495ED");
  assert.equal(fillOf('<a:prstClr val="dkSlateGray"/>').color, "#2F4F4F");
  assert.equal(fillOf('<a:prstClr val="medOrchid"/>').color, "#BA55D3");
  assert.equal(
    fillOf('<a:hslClr hue="14400000" sat="100000" lum="50000"/>').color,
    "#0000FF"
  );
  assert.equal(
    fillOf('<a:scrgbClr r="50000" g="0" b="100000"/>').color,
    "#BC00FF"
  );
  assert.deepEqual(
    fillOf(
      '<a:srgbClr val="FF0000"><a:alpha val="50000"/><a:alphaMod val="50000"/></a:srgbClr>'
    ),
    { color: "#FF0000", transparency: 0.75 }
  );
});

test("a shape on its side is anchored by its turned frame", () => {
  const read = (rot) =>
    readDrawingShapes(
      anchored([2, 5], [4, 15], sp(xfrm(`rot="${rot * 60000}"`, [0, 0, 1, 1]))),
      geo
    )[0];
  // 200 x 200 px at (200, 100) stays; use a 200 x 100 frame
  const lying = (rot) =>
    box(
      readDrawingShapes(
        anchored(
          [2, 5],
          [4, 10],
          sp(xfrm(`rot="${rot * 60000}"`, [0, 0, 1, 1]))
        ),
        geo
      )[0]
    );
  assert.equal(read(90).rot, 90);
  [0, 30, 44, 135, 180, 224, 315].forEach((rot) =>
    assert.deepEqual(lying(rot), [200, 100, 200, 100], `${rot}°`)
  );
  [45, 90, 134, 225, 270, 314].forEach((rot) =>
    assert.deepEqual(lying(rot), [250, 50, 100, 200], `${rot}°`)
  );
});

test("a rotated shape is written as Excel anchors it and comes back", async () => {
  const shape = {
    id: "s",
    prst: "rightArrow",
    rot: 90,
    from: { c: 2, r: 5, dx: 0, dy: 0 },
    to: { c: 4, r: 10, dx: 0, dy: 0 },
    fill: { color: "#4472C4" },
    line: null,
  };
  const { bytes, result } = await roundTrip([
    {
      name: "S",
      celldata: [],
      shapes: [shape],
      config: {
        columnlen: Object.fromEntries(new Array(8).fill(99).entries()),
        rowlen: Object.fromEntries(new Array(20).fill(19).entries()),
      },
    },
  ]);
  const xml = await zipText(bytes, "xl/drawings/drawing1.xml");
  const at = (tag) => {
    const part = xml.slice(xml.indexOf(`<xdr:${tag}>`));
    return ["col", "row"].map((n) =>
      Number(new RegExp(`<xdr:${n}>(\\d+)<`).exec(part)[1])
    );
  };
  // a 200 x 100 frame at (200, 100), turned: 100 x 200 at (250, 50)
  assert.deepEqual(
    [at("from"), at("to")],
    [
      [2, 2],
      [3, 12],
    ]
  );
  assert.match(xml, /<a:ext cx="1905000" cy="952500"\/>/);
  const [back] = result.sheets[0].shapes;
  assert.equal(back.rot, 90);
  assert.deepEqual(box(back), [200, 100, 200, 100]);
});

test("a group's rotation and flips move its members", () => {
  const group = (attrs) =>
    `<xdr:grpSp><xdr:nvGrpSpPr/><xdr:grpSpPr>${xfrm(
      attrs,
      [100, 100, 400, 200],
      `<a:chOff x="0" y="0"/><a:chExt cx="${px(200)}" cy="${px(100)}"/>`
    )}</xdr:grpSpPr>${sp(xfrm('rot="600000"', [0, 0, 50, 20]))}${sp(
      xfrm("", [100, 50, 100, 50])
    )}</xdr:grpSp>`;
  const read = (attrs) => {
    const [a] = readDrawingShapes(anchored([1, 5], [5, 15], group(attrs)), geo);
    return [box(a), a.rot ?? 0, !!a.flipH, !!a.flipV];
  };
  // members are drawn at twice their size in the group's box (100, 100)
  assert.deepEqual(read(""), [[100, 100, 100, 40], 10, false, false]);
  assert.deepEqual(read('flipH="1"'), [[400, 100, 100, 40], 350, true, false]);
  assert.deepEqual(read('flipV="true"'), [
    [100, 260, 100, 40],
    350,
    false,
    true,
  ]);
  assert.deepEqual(read('rot="10800000"'), [
    [400, 260, 100, 40],
    190,
    false,
    false,
  ]);
});

test("the end of a paragraph does not format its runs", () => {
  const [shape] = readDrawingShapes(
    anchored(
      [1, 1],
      [3, 5],
      sp(
        "",
        '<xdr:txBody><a:bodyPr/><a:p><a:r><a:rPr sz="1200"/><a:t>plain</a:t></a:r><a:endParaRPr sz="2400" b="1" i="1"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:endParaRPr></a:p></xdr:txBody>'
      )
    ),
    geo
  );
  assert.deepEqual(shape.text.paragraphs[0].runs, [
    { size: 12, text: "plain" },
  ]);
  assert.deepEqual(shape.text.defaults, { size: 24, color: "#000000" });
  const [empty] = readDrawingShapes(
    anchored(
      [1, 1],
      [3, 5],
      sp(
        "",
        '<xdr:txBody><a:bodyPr/><a:p><a:endParaRPr b="1"/></a:p></xdr:txBody>'
      )
    ),
    geo
  );
  assert.equal(empty.text.defaults.b, true);
});

test("an anchor past the end of a sheet is read at its last cell", () => {
  const start = performance.now();
  const [shape] = readDrawingShapes(
    anchored([0, -7], [2000000000, 3], sp("")),
    geo
  );
  assert.ok(performance.now() - start < 5000);
  assert.deepEqual([shape.from.r, shape.to.c, shape.to.r], [0, 16383, 3]);
});
