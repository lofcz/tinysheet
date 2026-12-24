import test from "node:test";
import assert from "node:assert/strict";
import JSZip from "jszip";
import { exportToXlsx } from "../dist/index.js";
import { importXlsx, zipText } from "./helpers.mjs";

const cell = (r, c, v) => ({
  r,
  c,
  v: {
    v,
    m: String(v),
    ct: { fa: "General", t: typeof v === "number" ? "n" : "g" },
  },
});
const LAST_ROW = 1048575;
const column = (c, last = 3) => ({
  sheetId: "a",
  row: [1, last],
  column: [c, c],
});
const chart = (type, series, extra) => ({
  id: "c",
  type,
  left: 0,
  top: 0,
  width: 300,
  height: 200,
  series: [series],
  ...extra,
});
const workbook = (extra) => [
  {
    id: "a",
    name: "A",
    celldata: [
      ["h", "v"],
      ["x", 1],
      ["y", 0],
      ["z", 3],
    ].flatMap((row, r) => row.map((v, c) => cell(r, c, v))),
    ...extra,
  },
];

test("charts of whole columns are exported, whatever their type", async () => {
  for (const type of [
    "column",
    "pie",
    "scatter",
    "bubble",
    "waterfall",
    "histogram",
    "pareto",
    "funnel",
  ])
    for (const displayBlanksAs of ["gap", "zero"]) {
      const series = {
        name: "S",
        values: column(1, LAST_ROW),
        categories: column(0, LAST_ROW),
      };
      const bytes = await exportToXlsx(
        workbook({ charts: [chart(type, series, { displayBlanksAs })] })
      );
      const [sheet] = (await importXlsx(bytes)).sheets;
      assert.deepEqual(
        sheet.charts[0].series[0].values.row,
        [1, LAST_ROW],
        `${type} ${displayBlanksAs}`
      );
    }
});

test("the cache of a chart has the cells with a value, zero included", async () => {
  const xml = await zipText(
    await exportToXlsx(
      workbook({
        charts: [
          chart(
            "column",
            { name: "S", values: column(1, 5), categories: column(0, 5) },
            { displayBlanksAs: "zero" }
          ),
        ],
      })
    ),
    "xl/charts/chart1.xml"
  );
  const values = /<c:val>.*<\/c:val>/s.exec(xml)[0];
  assert.match(values, /<c:ptCount val="5"\/>/);
  assert.deepEqual(
    [...values.matchAll(/<c:pt idx="(\d+)"><c:v>([^<]*)/g)].map((m) => [
      m[1],
      m[2],
    ]),
    [
      ["0", "1"],
      ["1", "0"],
      ["2", "3"],
    ]
  );
});

test("a chart shows cells of a saved sheet, whatever is in them", async () => {
  const value = (v, extra) => ({ v, m: String(v), ct: { t: "n" }, ...extra });
  const bytes = await exportToXlsx(
    workbook({
      celldata: [
        { r: 1, c: 0, v: value("a\u0001b", { ct: { t: "g", fa: "General" } }) },
        { r: 1, c: 1, v: value(1, { ct: { t: "n", fa: 5 } }) },
        { r: 2, c: 1, v: value(2, { ct: { t: "n", fa: '0"\u0001"' } }) },
      ],
      charts: [chart("column", { values: column(1), categories: column(0) })],
    })
  );
  const xml = await zipText(bytes, "xl/charts/chart1.xml");
  // eslint-disable-next-line no-control-regex
  assert.doesNotMatch(xml, /\u0001/);
  assert.match(xml, /<c:v>ab<\/c:v>/);
  assert.match(xml, /<c:v>1<\/c:v>.*<c:v>2<\/c:v>/s);
});

test("sparklines of a sheet the file does not have show #REF!", async () => {
  const xml = await zipText(
    await exportToXlsx(
      workbook({
        sparklineGroups: [
          {
            id: "g",
            type: "line",
            dateAxis: "Gone!A2:A4",
            sparklines: [
              { r: 0, c: 3, f: "Gone!B2:B4" },
              { r: 1, c: 3, f: "A!B2:B4" },
            ],
          },
        ],
      })
    ),
    "xl/worksheets/sheet1.xml"
  );
  assert.doesNotMatch(xml, /Gone/);
  assert.deepEqual(
    [...xml.matchAll(/<xm:f>([^<]*)/g)].map((m) => m[1]),
    ["#REF!", "A!B2:B4"]
  );
});

test("a long address of a picture in a cell is written in parts", async () => {
  const src = `https://example.com/${"a".repeat(300)}.png`;
  const xml = await zipText(
    await exportToXlsx([
      { name: "A", celldata: [{ r: 0, c: 0, v: { img: { src } } }] },
    ]),
    "xl/worksheets/sheet1.xml"
  );
  const formula = /IMAGE\(([^<]*)\)<\/f>/.exec(xml)[1];
  const parts = formula.replaceAll("&quot;", '"').split("&amp;");
  assert.ok(parts.length > 1 && parts.every((part) => part.length <= 257));
  assert.equal(parts.map((part) => part.slice(1, -1)).join(""), src);
});

test("an SVG placed in a cell is drawn as a PNG where there is a canvas", async () => {
  const svg = '<svg xmlns="http://www.w3.org/2000/svg" width="8" height="4"/>';
  const src = `data:image/svg+xml,${encodeURIComponent(svg)}`;
  const parts = async () => {
    const zip = await JSZip.loadAsync(
      await exportToXlsx([
        { name: "A", celldata: [{ r: 0, c: 0, v: { img: { src } } }] },
      ])
    );
    const rels = await zip
      .file("xl/richData/_rels/richValueRel.xml.rels")
      .async("string");
    const target = /Target="\.\.\/([^"]*)"/.exec(rels)[1];
    return [target, await zip.file(`xl/${target}`).async("string")];
  };
  const [name, content] = await parts();
  assert.match(name, /\.svg$/);
  assert.equal(content, svg);

  const { document, Image } = globalThis;
  let canvas;
  globalThis.document = {
    createElement: () => {
      canvas = {
        getContext: () => ({ drawImage() {} }),
        toDataURL: () => `data:image/png;base64,${btoa("drawn")}`,
      };
      return canvas;
    },
  };
  globalThis.Image = class {
    width = 8;
    height = 4;
    set src(_url) {
      queueMicrotask(() => this.onload());
    }
  };
  try {
    const [drawnName, drawn] = await parts();
    assert.match(drawnName, /\.png$/);
    assert.equal(drawn, "drawn");
    assert.deepEqual([canvas.width, canvas.height], [16, 8]);
  } finally {
    globalThis.document = document;
    globalThis.Image = Image;
  }
});

test("a setting DrawingML does not have leaves the chart its default", async () => {
  const junk = ["", -1, 1e9, "a<b", null, {}, []];
  const base = { name: "S", values: column(1), categories: column(0) };
  for (const value of junk) {
    const bytes = await exportToXlsx(
      workbook({
        charts: [
          chart(
            "column",
            { ...base, name: value, lineWidth: value, type: value },
            {
              id: value,
              title: value,
              legend: value,
              valueAxis: { min: value, max: value, labelPosition: value },
              gapWidth: value,
              overlap: value,
              formats: { chartArea: { lineWidth: value, effects: value } },
            }
          ),
        ],
      })
    );
    const xml = await zipText(bytes, "xl/charts/chart1.xml");
    const what = JSON.stringify(value);
    assert.doesNotMatch(xml, /val="(?:undefined|null|NaN|\[|a<b|-?1e)/, what);
    assert.match(xml, /<c:legendPos val="r"\/>|<c:plotVisOnly/, what);
  }
});

test("a shape keeps to the values of DrawingML", async () => {
  const shape = (extra) => ({
    id: "s",
    prst: "rect",
    from: { r: 1, c: 1, dx: 0, dy: 0 },
    to: { r: 3, c: 3, dx: 0, dy: 0 },
    ...extra,
  });
  const xml = async (extra) =>
    zipText(
      await exportToXlsx(workbook({ shapes: [shape(extra)] })),
      "xl/drawings/drawing1.xml"
    );
  assert.match(await xml({ prst: "no such" }), /prst="rect"/);
  assert.match(await xml({ prst: "flowChartMagneticDrum" }), /MagneticDrum"/);
  assert.match(await xml({ rot: 1e9 }), /rot="\d{1,8}"/);
  assert.match(
    await xml({ line: { color: "#000000", width: 1e9 } }),
    /<a:ln w="20116800">/
  );
  const text = { paragraphs: [{ align: "?", runs: [{ text: 5, size: 1e9 }] }] };
  const written = await xml({ text });
  assert.match(written, /<a:pPr algn="ctr"\/>/);
  assert.match(written, /sz="400000".*<a:t>5<\/a:t>/s);
  // beyond the grid: to its last cell
  assert.match(
    await xml({ to: { r: 1e9, c: 1e9, dx: 0, dy: 0 } }),
    /<xdr:col>16383<\/xdr:col>.*<xdr:row>1048575<\/xdr:row>/s
  );
  // no place at all
  const bytes = await exportToXlsx(
    workbook({ shapes: [shape({ from: { r: null, c: 0 } }), shape()] })
  );
  const [sheet] = (await importXlsx(bytes)).sheets;
  assert.equal(sheet.shapes.length, 1);
});
