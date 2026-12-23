// Chart and shape parts are untrusted: a few bytes must not cost the reader
// more than the part's own size.
import assert from "node:assert/strict";
import { test } from "node:test";
import { importChartExXml, importChartXml } from "../dist/index.js";

const LIMIT_MS = 5000;

function timed(run) {
  const start = performance.now();
  const out = run();
  const ms = performance.now() - start;
  assert.ok(ms < LIMIT_MS, `took ${Math.round(ms)} ms`);
  return out;
}

const column = (from, to) => ({
  sheetId: "1",
  row: [from - 1, to - 1],
  column: [0, 0],
});
const RANGES = {
  all: column(1, 1048576),
  one: column(1, 1),
  ten: column(1, 10),
  parts: { ...column(6, 7), areas: [column(2, 3), column(3, 4)] },
  block: { sheetId: "1", row: [0, 1048575], column: [0, 16383] },
};
const opts = { resolveRange: (ref) => RANGES[ref] ?? null };

const chart = (series) =>
  `<c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea><c:barChart>${series}</c:barChart></c:plotArea></c:chart></c:chartSpace>`;
const literal = (count, points) =>
  `<c:ser><c:val><c:numLit><c:ptCount val="${count}"/>${points
    .map(([i, v]) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)
    .join("")}</c:numLit></c:val></c:ser>`;
const read = (xml) => timed(() => importChartXml(chart(xml), opts));

test("a point count far beyond the points adds a bounded number of blanks", () => {
  const values = read(literal(400000000, [[0, 1]])).series[0].cache.values;
  assert.equal(values[0], 1);
  assert.ok(values.length <= 200000);
  const many = read(literal(1000000, [[0, 1]]).repeat(300));
  assert.equal(many.series.length, 300);
  assert.equal(many.series[299].cache.values[0], 1);
});

test("a point index no sheet can have is not read", () => {
  const values = read(
    literal(2, [
      [0, 1],
      [400000000, 2],
      [-3, 3],
    ])
  ).series[0].cache.values;
  assert.deepEqual(values, [1, null]);
  const point = (i) =>
    `<c:dPt><c:idx val="${i}"/><c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></c:spPr></c:dPt>`;
  const { pointColors } = read(`<c:ser>${point(400000000)}${point(1)}</c:ser>`)
    .series[0];
  assert.deepEqual(pointColors, ["", "#FF0000"]);
});

test("blank points of a cache keep their places", () => {
  const { values } = read(
    literal(5, [
      [1, 10],
      [3, 30],
    ])
  ).series[0].cache;
  assert.deepEqual(values, [null, 10, null, 30, null]);
});

test("filtered categories are found without testing every cell of a block", () => {
  const filtered = (full, shown) =>
    read(
      `<c:ser><c:val><c:numRef><c:f>${shown}</c:f><c:extLst><c:ext><c15:fullRef><c15:sqref>${full}</c15:sqref></c15:fullRef></c:ext></c:extLst></c:numRef></c:val></c:ser>`
    ).hiddenCategories;
  assert.equal(filtered("block", "one"), undefined);
  assert.equal(filtered("all", "one").length, 1048575);
  assert.deepEqual(filtered("ten", "parts"), [0, 4, 7, 8, 9]);
});

test("a chartex level with a huge point count is read in bounded time", () => {
  const xml = `<cx:chartSpace><cx:chartData><cx:data id="0"><cx:numDim type="val"><cx:lvl ptCount="400000000"><cx:pt idx="0">7</cx:pt></cx:lvl></cx:numDim></cx:data></cx:chartData><cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="funnel"><cx:dataId val="0"/></cx:series></cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>`;
  const { values } = timed(() => importChartExXml(xml, opts)).series[0].cache;
  assert.equal(values[0], 7);
  assert.ok(values.length <= 200000);
});
