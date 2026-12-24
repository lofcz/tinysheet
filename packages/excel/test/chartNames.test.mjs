// Charts whose series refer to defined names.
import test from "node:test";
import assert from "node:assert/strict";
import { namedChartRange, resolveChartModel } from "@lofcz/tinysheet-core";
import { exportToXlsx } from "../dist/index.js";
import { importXlsx, patchZip, zipText } from "./helpers.mjs";

const CHART = "xl/charts/chart1.xml";
const cell = (r, c, v) => ({
  r,
  c,
  v: {
    v,
    m: String(v),
    ct: { fa: "General", t: typeof v === "number" ? "n" : "g" },
  },
});
// the kinds of names of a budget template of Excel: a range, a union, an
// array, a formula
const definedNames = [
  { name: "Amounts", refersTo: "=S!$B$1:$B$3" },
  { name: "Some", refersTo: "=S!$B$1,S!$B$3" },
  { name: "Groups", refersTo: '={"one";"two"}' },
  { name: "Mirror", refersTo: "=CHOOSE({1,2},0,-S!$B$2)" },
  { name: "Own", refersTo: "=S!$A$1:$A$3", local: true },
];
const sheet = (series) => ({
  id: "s",
  name: "S",
  definedNames,
  celldata: [
    ...["x", "y", "z"].map((v, r) => cell(r, 0, v)),
    ...[5, 6, 7].map((v, r) => cell(r, 1, v)),
  ],
  charts: [
    {
      id: "c",
      type: "column",
      series,
      left: 200,
      top: 10,
      width: 400,
      height: 250,
    },
  ],
});
const series = [
  {
    values: namedChartRange("Amounts"),
    categories: namedChartRange("Own", "s"),
    nameRef: namedChartRange("Groups"),
  },
  { values: namedChartRange("Some"), categories: namedChartRange("Groups") },
  { values: namedChartRange("Mirror") },
];
const plotted = (sheets) =>
  resolveChartModel({ luckysheetfile: sheets }, sheets[0].charts[0]).series.map(
    (s) => s.values
  );

test("names are written as Excel has them, with their values", async () => {
  const bytes = await exportToXlsx([sheet(series)]);
  const xml = await zipText(bytes, CHART);
  const formulas = [...xml.matchAll(/<c:f>(.*?)<\/c:f>/g)].map(([, f]) => f);
  assert.deepEqual(formulas, [
    "[0]!Groups",
    "S!Own",
    "[0]!Amounts",
    "[0]!Groups",
    "[0]!Some",
    "[0]!Mirror",
  ]);
  const caches = [...xml.matchAll(/<c:val>.*?<\/c:val>/gs)].map(([val]) =>
    [...val.matchAll(/<c:v>(.*?)<\/c:v>/g)].map(([, v]) => Number(v))
  );
  assert.deepEqual(caches, [
    [5, 6, 7],
    [5, 7],
    [0, -6],
  ]);

  const { sheets } = await importXlsx(bytes);
  const [first, second, third] = sheets[0].charts[0].series;
  const { id } = sheets[0];
  assert.deepEqual(first.values, namedChartRange("Amounts"));
  assert.deepEqual(first.categories, namedChartRange("Own", id));
  assert.deepEqual(first.nameRef, namedChartRange("Groups"));
  assert.deepEqual(second.values, namedChartRange("Some"));
  assert.deepEqual(third.values, namedChartRange("Mirror"));
  // the names count, not what the file has cached
  const files = sheets.map((s) => ({
    ...s,
    charts: s.charts?.map((c) => ({
      ...c,
      series: c.series.map(({ cache, ...rest }) => rest),
    })),
  }));
  assert.deepEqual(plotted(files), [
    [5, 6, 7],
    [5, 7],
    [0, -6],
  ]);
});

test("a name the file does not have keeps the values it had", async () => {
  const bytes = await patchZip(
    await exportToXlsx([sheet(series.slice(0, 1))]),
    {
      [CHART]: (xml) => xml.replaceAll("Amounts", "Gone"),
    }
  );
  const { sheets } = await importXlsx(bytes);
  assert.deepEqual(plotted(sheets), [[5, 6, 7]]);
  const xml = await zipText(await exportToXlsx(sheets), CHART);
  assert.match(xml, /<c:f>\[0\]!Gone<\/c:f><c:numCache>.*?<c:v>7<\/c:v>/s);
});
