// Box-and-whisker charts, which files have as chartEx parts.
import test from "node:test";
import assert from "node:assert/strict";
import { exportToXlsx } from "../dist/index.js";
import { importXlsx, patchZip, zipText } from "./helpers.mjs";

const PART = "xl/charts/chart1.xml";
const cell = (r, c, v) => ({
  r,
  c,
  v: {
    v,
    m: String(v),
    ct: { fa: "General", t: typeof v === "number" ? "n" : "g" },
  },
});
const range = (c, from = 1, to = 6) => ({
  sheetId: "s",
  row: [from, to],
  column: [c, c],
});
const series = (c, more) => ({
  nameRef: range(c, 0, 0),
  values: range(c),
  categories: range(0),
  ...more,
});
const sheet = (chart) => ({
  id: "s",
  name: "S",
  celldata: [
    cell(0, 1, "Before"),
    cell(0, 2, "After"),
    ...["a", "a", "a", "b", "b", "b"].flatMap((name, i) => [
      cell(i + 1, 0, name),
      cell(i + 1, 1, i),
      cell(i + 1, 2, i * 2),
    ]),
  ],
  charts: [
    {
      id: "c",
      type: "boxWhisker",
      legend: "top",
      left: 200,
      top: 10,
      width: 400,
      height: 250,
      ...chart,
    },
  ],
});

test("series, their data and options are written and come back", async () => {
  const box = {
    quartileMethod: "inclusive",
    meanLine: true,
    meanMarker: false,
    innerPoints: true,
    outliers: false,
  };
  const chart = {
    title: "Boxes",
    gapWidth: 40,
    dataLabels: true,
    dataLabelOptions: { position: "left", separator: "; " },
    series: [
      series(1, { color: "#112233", outline: "#445566", box }),
      series(2, { filtered: true }),
    ],
  };
  const bytes = await exportToXlsx([sheet(chart)]);
  const xml = await zipText(bytes, PART);
  const layouts = [...xml.matchAll(/<cx:layoutPr>.*?<\/cx:layoutPr>/g)].map(
    ([text]) => text
  );
  assert.deepEqual(layouts, [
    '<cx:layoutPr><cx:visibility meanLine="1" meanMarker="0" nonoutliers="1" outliers="0"/><cx:statistics quartileMethod="inclusive"/></cx:layoutPr>',
    '<cx:layoutPr><cx:visibility meanLine="0" meanMarker="1" nonoutliers="0" outliers="1"/><cx:statistics quartileMethod="exclusive"/></cx:layoutPr>',
  ]);
  assert.match(
    xml,
    /<cx:data id="1"><cx:strDim type="cat"><cx:f>S!\$A\$2:\$A\$7</
  );
  assert.match(xml, /<cx:dataLabels pos="l">/);

  const { sheets } = await importXlsx(bytes);
  const [back] = sheets[0].charts;
  const { id } = sheets[0];
  assert.equal(back.type, "boxWhisker");
  assert.equal(back.title, "Boxes");
  assert.equal(back.gapWidth, 40);
  assert.equal(back.legend, "top");
  assert.deepEqual(back.dataLabelOptions, chart.dataLabelOptions);
  assert.equal(back.series.length, 2);
  const [first, second] = back.series;
  assert.deepEqual(first.box, box);
  assert.equal(first.color.toLowerCase(), "#112233");
  assert.equal(first.outline.toLowerCase(), "#445566");
  assert.equal(second.filtered, true);
  assert.equal(second.box, undefined);
  assert.deepEqual(second.values, { ...range(2), sheetId: id });
  assert.deepEqual(second.categories, { ...range(0), sheetId: id });
  assert.deepEqual(second.cache.values, [0, 2, 4, 6, 8, 10]);
});

test("a part with the least a file may have is read", async () => {
  const bytes = await exportToXlsx([sheet({ series: [series(1)] })]);
  const patched = await patchZip(bytes, {
    [PART]: (xml) =>
      xml
        .replace(/<cx:layoutPr>.*?<\/cx:layoutPr>/, "")
        .replace(/<cx:spPr>.*?<\/cx:spPr>/g, "")
        .replace(/ gapWidth="[^"]*"/, ""),
  });
  const { sheets } = await importXlsx(patched);
  const [chart] = sheets[0].charts;
  assert.equal(chart.type, "boxWhisker");
  assert.equal(chart.series[0].box, undefined);
  assert.equal(chart.series[0].outline, undefined);
  assert.equal(chart.gapWidth, undefined);
});
