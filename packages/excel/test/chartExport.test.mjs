// What a chart part written by exportToXlsx keeps.
import assert from "node:assert/strict";
import { test } from "node:test";
import {
  chartExToXml,
  chartToXml,
  importChartExXml,
  importChartXml,
} from "../dist/index.js";
import { roundTrip, zipText } from "./helpers.mjs";

const cell = (v, m, fa, t = "n") => ({ v, m, ct: { fa, t } });
const DAY = 45292;
const data = [0, 1, 2].map((i) => [
  cell(DAY + i, `${i + 1}/1/2024`, "d/m/yyyy", "d"),
  cell(i + 1, String(i + 1), "General"),
]);
const sheet = { name: "S", id: "1", data, config: {} };
const range = (c) => ({ sheetId: "1", row: [0, 2], column: [c, c] });
const chart = (extra) => ({
  id: "c",
  type: "line",
  series: [{ name: "s", categories: range(0), values: range(1) }],
  left: 0,
  top: 0,
  width: 400,
  height: 300,
  ...extra,
});
const xmlOf = (extra) => chartToXml({ luckysheetfile: [sheet] }, chart(extra));
const read = (xml) => importChartXml(xml, { resolveRange: () => null });

test("scales of value and X axes are written and read", () => {
  const scale = { min: 1, max: 1000, logBase: 10 };
  const x = { min: 2, max: 8, majorUnit: 2 };
  const xml = xmlOf({
    type: "scatter",
    valueAxis: scale,
    categoryAxisScale: x,
  });
  assert.match(
    xml,
    /<c:scaling><c:logBase val="10"\/><c:orientation val="minMax"\/><c:max val="1000"\/><c:min val="1"\/><\/c:scaling>/
  );
  const back = read(xml);
  assert.deepEqual(back.valueAxis, scale);
  assert.deepEqual(back.categoryAxisScale, x);
  assert.equal(
    read(xml.replace('logBase val="10"', 'logBase val="1"')).valueAxis.logBase,
    undefined
  );
});

test("date categories keep their values in the cache", () => {
  const xml = xmlOf();
  const cat = /<c:cat>.*?<\/c:cat>/.exec(xml)[0];
  assert.match(cat, /<c:formatCode>d\/m\/yyyy<\/c:formatCode>/);
  assert.deepEqual(
    Array.from(cat.matchAll(/<c:v>([^<]*)/g)).map((m) => Number(m[1])),
    [DAY, DAY + 1, DAY + 2]
  );
});

test("labels on the last point keep their format and separator", () => {
  const xml = xmlOf({
    dataLabels: true,
    dataLabelOptions: {
      lastPointOnly: true,
      showSeriesName: true,
      numberFormat: "0.00",
      separator: "; ",
      position: "above",
    },
  });
  const label = /<c:dLbl>.*?<\/c:dLbl>/.exec(xml)[0];
  assert.deepEqual(
    Array.from(label.matchAll(/<c:(\w+)/g)).map((m) => m[1]),
    [
      "dLbl",
      "idx",
      "numFmt",
      "dLblPos",
      "showLegendKey",
      "showVal",
      "showCatName",
      "showSerName",
      "showPercent",
      "showBubbleSize",
      "separator",
    ]
  );
  const back = read(xml);
  assert.equal(back.dataLabelOptions.numberFormat, "0.00");
  assert.equal(back.dataLabelOptions.separator, "; ");
});

test("a chart far down a sheet is anchored at its row", async () => {
  const { bytes } = await roundTrip([
    {
      name: "S",
      id: "1",
      celldata: [],
      charts: [
        chart({
          type: "column",
          placement: "absolute",
          top: 600000,
          series: [],
        }),
      ],
    },
  ]);
  const xml = await zipText(bytes, "xl/drawings/drawing1.xml");
  // rows of 19 px and their grid line
  assert.equal(/<xdr:row>(\d+)</.exec(xml)[1], "30000");
});

const barGroup = (xml) => /<c:barChart>.*?<\/c:barChart>/.exec(xml)[0];

test("gap width and overlap are written and read, per axis", () => {
  const series = [0, 1].map((i) => ({
    name: "s",
    values: range(1),
    secondary: i === 1 || undefined,
  }));
  const settings = {
    gapWidth: 219,
    overlap: -27,
    secondaryGapWidth: 40,
    secondaryOverlap: 10,
  };
  const xml = xmlOf({ type: "column", series, ...settings });
  assert.match(
    barGroup(xml),
    /<\/c:dLbls><c:gapWidth val="219"\/><c:overlap val="-27"\/><c:axId/
  );
  const back = read(xml);
  Object.entries(settings).forEach(([k, v]) => assert.equal(back[k], v, k));
});

test("bars as a new chart has them set nothing", () => {
  ["clustered", "stacked", "percentStacked"].forEach((grouping) => {
    const back = read(xmlOf({ type: "column", grouping }));
    assert.equal(back.gapWidth, undefined);
    assert.equal(back.overlap, undefined);
  });
  // stacked bars without the element stand side by side
  const xml = xmlOf({ type: "column", grouping: "stacked" });
  assert.equal(read(xml.replace(/<c:overlap [^>]*>/, "")).overlap, 0);
  assert.equal(
    read(xml.replace('gapWidth val="150"', 'gapWidth val="70000"')).gapWidth,
    500
  );
});

test("smoothed lines are written and read per series", () => {
  const series = [true, undefined].map((smooth) => ({
    name: "s",
    values: range(1),
    smooth,
  }));
  ["line", "scatter"].forEach((type) => {
    const xml = xmlOf({ type, series, scatterLines: true });
    assert.deepEqual(
      Array.from(xml.matchAll(/<c:smooth val="(\d)"\/><\/c:ser>/g)).map(
        (m) => m[1]
      ),
      ["1", "0"]
    );
    assert.deepEqual(
      read(xml).series.map((s) => s.smooth),
      [true, undefined]
    );
  });
  const old = xmlOf({ type: "scatter", series, scatterLines: true })
    .replace(/<c:smooth [^>]*>/g, "")
    .replace("lineMarker", "smoothMarker");
  assert.deepEqual(
    read(old).series.map((s) => s.smooth),
    [true, true]
  );
});

test("the gap of a waterfall chart is written and read", () => {
  const base = { type: "waterfall", series: [{ name: "s", values: range(1) }] };
  const file = { luckysheetfile: [sheet] };
  const readEx = (xml) => importChartExXml(xml, { resolveRange: () => null });
  const xml = chartExToXml(file, chart({ ...base, gapWidth: 120 }));
  assert.match(xml, /<cx:catScaling gapWidth="1.2"\/>/);
  assert.equal(readEx(xml).gapWidth, 120);
  assert.equal(readEx(chartExToXml(file, chart(base))).gapWidth, undefined);
});

const axes = {
  valueAxis: { min: -5, max: 5, majorUnit: 5, minorUnit: 1, reversed: true },
  categoryAxisOptions: { reversed: true },
};

test("reversed axes and the minor unit are written and read", () => {
  ["column", "bar", "line", "area", "stock", "scatter", "bubble"].forEach(
    (type) => {
      const xml = xmlOf({ type, ...axes });
      assert.match(
        xml,
        /<c:orientation val="maxMin"\/><c:max val="5"\/><c:min val="-5"\/>/
      );
      assert.match(
        xml,
        /<c:majorUnit val="5"\/><c:minorUnit val="1"\/><\/c:valAx>/
      );
      const back = read(xml);
      assert.equal(back.type, type);
      Object.entries(axes.valueAxis).forEach(([k, v]) =>
        assert.equal(back.valueAxis[k], v, `${type} ${k}`)
      );
      assert.deepEqual(back.categoryAxisOptions, axes.categoryAxisOptions);
    }
  );
  const xy = { type: "scatter", categoryAxisScale: { minorUnit: 0.5 } };
  assert.deepEqual(read(xmlOf(xy)).categoryAxisScale, { minorUnit: 0.5 });
});

const axisXml = (xml, name) =>
  new RegExp(`<c:${name}>.*?</c:${name}>`).exec(xml)[0];

test("where an axis crosses is written with the axis that crosses it", () => {
  const settings = {
    valueAxis: { crossesAt: 2.5 },
    categoryAxisOptions: { crosses: "max", crossBetween: "midCat" },
  };
  const xml = xmlOf({ type: "column", ...settings });
  assert.match(
    axisXml(xml, "catAx"),
    /<c:crossAx [^>]*><c:crossesAt val="2.5"\/><c:auto/
  );
  assert.match(
    axisXml(xml, "valAx"),
    /<c:axPos val="r"\/>.*<c:crossAx [^>]*><c:crosses val="max"\/><c:crossBetween val="midCat"\/>/
  );
  const back = read(xml);
  assert.equal(back.valueAxis.crossesAt, 2.5);
  assert.deepEqual(back.categoryAxisOptions, settings.categoryAxisOptions);
  const scatter = read(
    xmlOf({
      type: "scatter",
      valueAxis: { crosses: "min" },
      categoryAxisOptions: { crossesAt: 7 },
    })
  );
  assert.equal(scatter.valueAxis.crosses, "min");
  assert.deepEqual(scatter.categoryAxisOptions, { crossesAt: 7 });
});

test("the secondary axis has its own order, unit and crossing", () => {
  const secondaryValueAxis = { reversed: true, minorUnit: 3, crossesAt: 4 };
  const series = [undefined, true].map((secondary) => ({
    name: "s",
    values: range(1),
    secondary,
  }));
  const back = read(xmlOf({ type: "column", series, secondaryValueAxis }));
  Object.entries(secondaryValueAxis).forEach(([k, v]) =>
    assert.equal(back.secondaryValueAxis[k], v)
  );
  assert.equal(back.valueAxis?.reversed, undefined);
});

test("axes as a new chart has them set nothing", () => {
  [
    "column",
    "bar",
    "line",
    "area",
    "stock",
    "scatter",
    "bubble",
    "radar",
  ].forEach((type) => {
    const back = read(xmlOf({ type }));
    assert.equal(back.categoryAxisOptions, undefined, type);
    assert.equal(back.categoryAxisScale, undefined, type);
    ["reversed", "crosses", "crossesAt", "minorUnit"].forEach((k) =>
      assert.equal(back.valueAxis?.[k], undefined, type)
    );
  });
});

test("label positions are written and read for each axis", () => {
  const positions = (xml) =>
    Array.from(xml.matchAll(/<c:tickLblPos val="(\w+)"\/>/g)).map((m) => m[1]);
  ["column", "scatter"].forEach((type) => {
    ["nextTo", "low", "high", "none"].forEach((labelPosition) => {
      const xml = xmlOf({
        type,
        valueAxis: { labelPosition },
        categoryAxisOptions: { labelPosition },
      });
      assert.deepEqual(positions(xml), [labelPosition, labelPosition]);
      const again = chartToXml({ luckysheetfile: [sheet] }, chart(read(xml)));
      assert.deepEqual(positions(again), [labelPosition, labelPosition]);
    });
  });
  // a new chart: category labels clear of negative values, as it is drawn
  const plain = xmlOf({ type: "column" });
  assert.deepEqual(positions(plain), ["low", "nextTo"]);
  assert.equal(read(plain).categoryAxisOptions, undefined);
  // Excel's own: beside the axis
  const excel = read(plain.replace('"low"', '"nextTo"'));
  assert.deepEqual(excel.categoryAxisOptions, { labelPosition: "nextTo" });
  const without = read(plain.replace(/<c:tickLblPos [^>]*>/g, ""));
  assert.deepEqual(without.categoryAxisOptions, { labelPosition: "nextTo" });
});

const pair = [undefined, true].map((secondary) => ({
  name: "s",
  values: range(1),
  categories: range(0),
  secondary,
}));

test("the secondary category axis is kept, shown or not", () => {
  const cases = [
    { visible: true, title: "Top", reversed: true, crosses: "min" },
    { visible: true, crossesAt: 2, crossBetween: "midCat" },
    { visible: true, labelPosition: "high", text: true },
    { reversed: true },
    { visible: true, date: { baseUnit: "months", majorUnit: 2 } },
    {
      visible: true,
      gridlines: true,
      minorGridlines: true,
      crossesAt: 45300,
      date: { min: 45292, max: 45400, minorUnit: 7, minorTimeUnit: "days" },
    },
  ];
  cases.forEach((secondaryCategoryAxis) => {
    const xml = xmlOf({ type: "column", series: pair, secondaryCategoryAxis });
    assert.deepEqual(read(xml).secondaryCategoryAxis, secondaryCategoryAxis);
  });
  const xml = xmlOf({ type: "column", series: pair });
  assert.equal(read(xml).secondaryCategoryAxis, undefined);
  // with a reversed primary axis the hidden one is written the same way
  const reversed = xmlOf({
    type: "column",
    series: pair,
    categoryAxisOptions: { reversed: true },
  });
  assert.equal(read(reversed).secondaryCategoryAxis, undefined);
  assert.equal(reversed.match(/maxMin/g).length, 2);
});

test("a date axis is written in schema order and read", () => {
  const date = {
    baseUnit: "days",
    majorUnit: 2,
    majorTimeUnit: "months",
    minorUnit: 14,
    minorTimeUnit: "days",
    min: 45292,
    max: 45657,
    auto: false,
  };
  const options = { date, crossesAt: 45400, reversed: true };
  const xml = xmlOf({ type: "line", categoryAxisOptions: options });
  assert.match(
    axisXml(xml, "dateAx"),
    /<c:scaling><c:orientation val="maxMin"\/><c:max val="45657"\/><c:min val="45292"\/><\/c:scaling>/
  );
  assert.match(
    xml,
    /<c:auto val="0"\/><c:lblOffset val="100"\/><c:baseTimeUnit val="days"\/><c:majorUnit val="2"\/><c:majorTimeUnit val="months"\/><c:minorUnit val="14"\/><c:minorTimeUnit val="days"\/><\/c:dateAx>/
  );
  assert.match(axisXml(xml, "valAx"), /<c:crossesAt val="45400"\/>/);
  assert.deepEqual(read(xml).categoryAxisOptions, options);
  // the hidden secondary axis is a date axis too
  const both = xmlOf({
    type: "line",
    series: pair,
    categoryAxisOptions: { date: {} },
  });
  assert.equal(both.match(/<c:dateAx>/g).length, 2);
  assert.equal(read(both).secondaryCategoryAxis, undefined);
  const text = { text: true };
  const textual = xmlOf({ type: "line", categoryAxisOptions: text });
  assert.match(axisXml(textual, "catAx"), /<c:auto val="0"\/>/);
  assert.deepEqual(read(textual).categoryAxisOptions, text);
});

const combo = (types) =>
  types.map(([type, secondary]) => ({
    name: "s",
    values: range(1),
    type,
    secondary,
  }));

test("each group of a combination has its own grouping", () => {
  const chartOf = {
    type: "combo",
    grouping: "stacked",
    groupings: { line: "clustered", secondaryColumn: "percentStacked" },
    series: combo([
      ["column"],
      ["column"],
      ["line"],
      ["line"],
      ["column", true],
    ]),
  };
  const xml = xmlOf(chartOf);
  assert.deepEqual(
    Array.from(xml.matchAll(/<c:grouping val="(\w+)"/g)).map((m) => m[1]),
    ["stacked", "standard", "percentStacked"]
  );
  // stacked bars lie on each other, on either axis
  assert.equal(xml.match(/<c:overlap val="100"\/>/g).length, 2);
  assert.equal(xml.match(/formatCode="0%"/g).length, 1);
  const back = read(xml);
  assert.equal(back.grouping, "stacked");
  assert.deepEqual(back.groupings, chartOf.groupings);
  assert.equal(
    read(xmlOf({ ...chartOf, groupings: undefined })).groupings,
    undefined
  );
});

test("deleted legend entries stay deleted", () => {
  const xml = xmlOf({
    type: "combo",
    series: combo([["line"], ["column"], ["column", true], ["column"]]).map(
      (s, i) => (i === 0 || i === 3 ? { ...s, legendHidden: true } : s)
    ),
  });
  // columns on the primary axis, on the secondary one, then the line
  assert.match(
    xml,
    /<c:legendPos val="r"\/><c:legendEntry><c:idx val="1"\/><c:delete val="1"\/><\/c:legendEntry><c:legendEntry><c:idx val="3"\/><c:delete val="1"\/><\/c:legendEntry><c:overlay/
  );
  const back = read(xml);
  assert.deepEqual(
    back.series
      .filter((s) => s.legendHidden)
      .map((s) => s.type)
      .sort(),
    ["column", "line"]
  );
  const trend = [{ type: "linear" }, { type: "linear", legendHidden: true }];
  const lines = read(
    xmlOf({
      type: "line",
      series: [{ name: "s", values: range(1), trendlines: trend }],
    })
  );
  assert.deepEqual(
    lines.series[0].trendlines.map((t) => !!t.legendHidden),
    [false, true]
  );
  const pie = { type: "pie", series: [{ name: "s", values: range(1) }] };
  assert.deepEqual(
    read(xmlOf({ ...pie, hiddenLegendPoints: [0, 2] })).hiddenLegendPoints,
    [0, 2]
  );
  assert.equal(read(xmlOf(pie)).hiddenLegendPoints, undefined);
  // an entry that is only formatted is listed
  const formatted = read(
    xmlOf({ type: "line" }).replace(
      "<c:overlay",
      '<c:legendEntry><c:idx val="0"/></c:legendEntry><c:overlay'
    )
  );
  assert.ok(formatted.series.every((s) => !s.legendHidden));
});

test("the secondary axes keep their format, titles, gridlines and number format", () => {
  const extra = {
    type: "column",
    series: pair,
    axes: { secondaryValue: false },
    secondaryGridlines: true,
    secondaryMinorGridlines: true,
    secondaryValueAxisTitle: "Share",
    secondaryValueAxis: { numberFormat: "0.0", sourceLinked: false },
    secondaryCategoryAxis: {
      visible: true,
      title: "Day",
      labelInterval: 2,
      numberFormat: "mmm",
      sourceLinked: false,
    },
    categoryAxisOptions: { labelInterval: 3 },
    formats: {
      valueAxis: { text: "#ff0000" },
      secondaryValueAxis: { text: "#00ff00", line: null },
      secondaryCategoryAxis: { text: "#0000ff" },
      secondaryValueAxisTitle: { text: "#112233" },
      secondaryCategoryAxisTitle: { text: "#332211" },
    },
  };
  const back = read(xmlOf(extra));
  Object.keys(extra)
    .filter((key) => !["type", "series"].includes(key))
    .forEach((key) => {
      const own = JSON.parse(
        JSON.stringify(back[key]).replace(/#[0-9A-F]{6}/g, (c) =>
          c.toLowerCase()
        )
      );
      if (key === "formats")
        Object.entries(extra.formats).forEach(([el, f]) =>
          assert.deepEqual(own[el], f, el)
        );
      else assert.deepEqual(own, extra[key], key);
    });
  // the skip is written before the marks' and the multi-level flag
  assert.match(
    axisXml(xmlOf({ categoryAxisOptions: { labelInterval: 3 } }), "catAx"),
    /<c:tickLblSkip val="3"\/><c:noMultiLvlLbl/
  );
});

test("the axes of Office 2016 charts are written and read", () => {
  const kinds = ["waterfall", "histogram", "pareto"];
  kinds.forEach((type) => {
    const extra = {
      type,
      axes: { category: false },
      gridlines: false,
      categoryGridlines: true,
      minorGridlines: true,
      valueAxisTitle: "Amount",
      valueAxis: {
        min: 1,
        max: 40,
        majorUnit: 5,
        numberFormat: "0.00",
        sourceLinked: false,
      },
      formats: {
        valueAxis: { text: "#ff0000" },
        plotArea: { fill: "#eeeeee" },
      },
    };
    const xml = chartExToXml({ luckysheetfile: [sheet] }, chart(extra));
    const back = importChartExXml(xml, { resolveRange: () => null });
    assert.deepEqual(back.axes, extra.axes, type);
    assert.equal(back.gridlines, false, type);
    assert.equal(back.categoryGridlines, true, type);
    assert.equal(back.minorGridlines, true, type);
    assert.equal(back.valueAxisTitle, "Amount", type);
    assert.deepEqual(back.valueAxis, extra.valueAxis, type);
    assert.equal(back.formats.valueAxis.text.toLowerCase(), "#ff0000", type);
    assert.equal(back.formats.plotArea.fill.toLowerCase(), "#eeeeee", type);
  });
  const hidden = chartExToXml(
    { luckysheetfile: [sheet] },
    chart({ type: "pareto", axes: { secondaryValue: false } })
  );
  assert.deepEqual(
    importChartExXml(hidden, { resolveRange: () => null }).axes,
    { secondaryValue: false }
  );
  const funnel = chartExToXml(
    { luckysheetfile: [sheet] },
    chart({ type: "funnel", categoryAxisTitle: "Stage" })
  );
  assert.equal(
    importChartExXml(funnel, { resolveRange: () => null }).categoryAxisTitle,
    "Stage"
  );
});

test("the line and the markers of each series are kept", () => {
  const own = [
    { lineWidth: 1.5, lineDash: "sysDash" },
    { lines: false },
    { markers: false },
  ];
  ["line", "scatter"].forEach((type) => {
    const xml = xmlOf({
      type,
      markers: true,
      scatterLines: true,
      series: own.map((o) => ({ name: "s", values: range(1), ...o })),
    });
    const back = read(xml);
    assert.equal(back.markers, true, type);
    assert.deepEqual(
      back.series.map(({ lineWidth, lineDash, lines, markers }) =>
        JSON.parse(JSON.stringify({ lineWidth, lineDash, lines, markers }))
      ),
      own,
      type
    );
  });
  // columns say nothing about the markers of the lines
  const mixed = read(
    xmlOf({
      type: "combo",
      markers: false,
      series: combo([["column"], ["line"]]),
    })
  );
  assert.equal(mixed.markers, false);
  assert.ok(mixed.series.every((s) => s.markers === undefined));
});

test("Shape Effects of a line are kept", () => {
  const effects = { glow: { color: "#FF0000", radius: 5 } };
  const xml = xmlOf({
    type: "line",
    series: [{ name: "s", values: range(1), effects }],
  });
  assert.match(xml, /<\/a:ln><a:effectLst>/);
  assert.ok(read(xml).series[0].effects.glow);
});

test("a stock chart with volume has its prices", () => {
  const ax = (a, b) => `<c:axId val="${a}"/><c:axId val="${b}"/>`;
  const ser = (i, extra) =>
    `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:v>s${i}</c:v></c:tx>${extra}<c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>${i + 1}</c:v></c:pt></c:numLit></c:val></c:ser>`;
  const price = (i, symbol) =>
    ser(
      i,
      `<c:spPr><a:ln w="25400"><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="${symbol}"/></c:marker>`
    );
  const back = read(
    `<c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea>` +
      `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${ser(0, "")}${ax(1, 2)}</c:barChart>` +
      `<c:stockChart>${price(1, "none")}${price(2, "none")}${price(3, "dash")}<c:hiLowLines/>${ax(3, 4)}</c:stockChart>` +
      `<c:catAx><c:axId val="1"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:crossAx val="1"/></c:valAx>` +
      `<c:catAx><c:axId val="3"/><c:delete val="1"/><c:crossAx val="4"/></c:catAx><c:valAx><c:axId val="4"/><c:crossAx val="3"/></c:valAx>` +
      `</c:plotArea></c:chart></c:chartSpace>`
  );
  assert.equal(back.type, "combo");
  assert.deepEqual(
    back.series.map((s) => [s.type, !!s.secondary, s.lines, s.markers]),
    [
      ["column", false, undefined, undefined],
      ["line", true, false, false],
      ["line", true, false, false],
      ["line", true, false, undefined],
    ]
  );
  assert.equal(back.hiLowLines, true);
});

test("linked titles keep their cells", () => {
  const ref = { sheetId: "1", row: [1, 1], column: [1, 1] };
  const resolveRange = (f) => (f === "S!$B$2" ? ref : null);
  const titled = {
    title: "2",
    valueAxisTitle: "2",
    titleLinks: {
      title: { ref, text: "2" },
      valueAxisTitle: { ref, text: "2" },
    },
  };
  const xml = xmlOf(titled);
  assert.match(
    xml,
    /<c:title><c:tx><c:strRef><c:f>S!\$B\$2<\/c:f><c:strCache><c:ptCount val="1"\/><c:pt idx="0"><c:v>2</
  );
  const back = importChartXml(xml, { resolveRange });
  assert.equal(back.title, "2");
  assert.equal(back.valueAxisTitle, "2");
  assert.deepEqual(back.titleLinks, titled.titleLinks);
  const ex = importChartExXml(
    chartExToXml(
      { luckysheetfile: [sheet] },
      chart({ type: "waterfall", ...titled })
    ),
    { resolveRange }
  );
  assert.deepEqual(ex.titleLinks, titled.titleLinks);
  // a range that is not there leaves the text
  const lost = read(xml);
  assert.equal(lost.valueAxisTitle, "2");
  assert.equal(lost.titleLinks, undefined);
});

test("points over columns are kept, on either axis", () => {
  [false, true].forEach((secondary) => {
    const xml = xmlOf({
      type: "combo",
      series: [
        { name: "s", type: "column", categories: range(0), values: range(1) },
        {
          name: "p",
          type: "line",
          scatter: true,
          lines: false,
          categories: range(1),
          values: range(1),
          ...(secondary ? { secondary } : {}),
        },
      ],
    });
    assert.match(xml, /<c:scatterChart>.*<c:xVal>.*<c:yVal>/);
    const back = read(xml);
    assert.equal(back.type, "combo");
    assert.deepEqual(
      back.series.map((s) => [s.type, !!s.scatter, !!s.secondary, s.lines]),
      [
        ["column", false, false, undefined],
        ["line", true, secondary, false],
      ]
    );
  });
});

const shape = (back) =>
  back.series.map((s) => [s.type, !!s.scatter, !!s.secondary]);

test("horizontal bars keep the other types beside them", () => {
  const kinds = {
    line: [{ type: "line" }, /<c:lineChart>/],
    area: [{ type: "area" }, /<c:areaChart>/],
    column: [{ type: "column" }, /<c:barDir val="col"\/>/],
    points: [{ type: "line", scatter: true, lines: false }, /<c:scatterChart>/],
  };
  Object.entries(kinds).forEach(([name, [other, group]]) => {
    const series = [
      { name: "b", type: "bar", categories: range(0), values: range(1) },
      {
        name: "o",
        categories: range(0),
        values: range(1),
        secondary: true,
        ...other,
      },
    ];
    const xml = xmlOf({ type: "combo", series });
    assert.match(xml, /<c:barDir val="bar"\/>/, name);
    assert.match(xml, group, name);
    const places = Array.from(
      xml.matchAll(/<c:(cat|val)Ax><c:axId val="\d+"\/>.*?<c:axPos val="(\w)"/g)
    ).map((m) => m[2]);
    // the bars' categories on the left, values below; the others across
    assert.deepEqual(places.slice(0, 2), ["l", "b"], name);
    assert.equal(places[3], "r", name);
    const back = read(xml);
    assert.equal(back.type, "combo", name);
    assert.deepEqual(shape(back), shape({ series }), name);
  });
  const two = read(
    xmlOf({
      type: "bar",
      series: [
        { name: "a", values: range(1) },
        { name: "b", values: range(1), secondary: true },
      ],
    })
  );
  assert.equal(two.type, "bar");
  assert.deepEqual(
    two.series.map((s) => !!s.secondary),
    [false, true]
  );
});

test("scatter series keep an X axis of their own", () => {
  const own = {
    secondaryCategoryAxis: {
      visible: true,
      title: "X",
      gridlines: true,
      reversed: true,
      numberFormat: "0.0",
      sourceLinked: false,
    },
    secondaryCategoryAxisScale: { min: 1, max: 9, majorUnit: 2 },
  };
  const series = [
    { name: "s", type: "column", categories: range(0), values: range(1) },
    {
      name: "p",
      type: "line",
      scatter: true,
      secondary: true,
      categories: range(1),
      values: range(1),
    },
  ];
  const xml = xmlOf({ type: "combo", series, ...own });
  // one category axis; scatter groups need two axes of values
  assert.equal(xml.match(/<c:catAx>/g).length, 1);
  assert.equal(xml.match(/<c:valAx>/g).length, 3);
  const back = read(xml);
  Object.keys(own).forEach((key) => assert.deepEqual(back[key], own[key], key));
  assert.deepEqual(shape(back), shape({ series }));
  // deleted: the points stand over the categories
  const plain = read(xmlOf({ type: "combo", series }));
  assert.equal(plain.secondaryCategoryAxis, undefined);
  assert.deepEqual(shape(plain), shape({ series }));
});

test("markers are kept, and those of a file that does not say are Excel's", () => {
  const markers = [
    { symbol: "square", size: 9 },
    { symbol: "x" },
    { fill: null, line: "#FF0000", lineWidth: 2 },
    { symbol: "dash", fill: "#00FF00", line: null },
    undefined,
  ];
  ["line", "scatter", "radar"].forEach((type) => {
    const back = read(
      xmlOf({
        type,
        scatterLines: true,
        series: markers.map((marker) => ({
          name: "s",
          values: range(1),
          marker,
        })),
      })
    );
    assert.deepEqual(
      back.series.map((s) => s.marker),
      markers,
      type
    );
  });
  // [MS-OI29500] 2.1.1495: c:marker of the group does not count
  const bare = xmlOf({
    type: "line",
    series: [0, 1, 2].map(() => ({ name: "s", values: range(1) })),
  })
    .replace(/<c:marker><c:symbol.*?<\/c:marker>/g, "")
    .replace('<c:marker val="1"/>', '<c:marker val="0"/>');
  const auto = read(bare);
  assert.equal(auto.markers, true);
  assert.deepEqual(
    auto.series.map((s) => s.marker?.symbol),
    ["diamond", "square", "triangle"]
  );
});

test("points and series of a radar keep their own markers", () => {
  const pointMarkers = {
    1: { symbol: "square", size: 9, fill: "#FF0000" },
    2: null,
    3: {},
  };
  const marker = { symbol: "diamond", size: 8 };
  ["line", "scatter", "radar"].forEach((type) => {
    const back = read(
      xmlOf({
        type,
        scatterLines: true,
        series: [
          { name: "a", values: range(1), marker, pointMarkers },
          { name: "b", values: range(1), markers: false },
          { name: "c", values: range(1), lines: false },
        ],
      })
    );
    assert.deepEqual(back.series[0].marker, marker, type);
    assert.deepEqual(Object.keys(back.series[0].pointMarkers).length > 1, true);
    assert.equal(back.series[0].pointMarkers[2], null, type);
    assert.deepEqual(back.series[0].pointMarkers[1], pointMarkers[1], type);
    assert.equal(back.series[1].markers, false, type);
    assert.equal(back.series[2].lines, false, type);
  });
});

test("bars, columns or lines may be the ones on the secondary axes", () => {
  [
    [{ type: "line" }, { type: "bar", secondary: true }],
    [{ type: "line" }, { type: "column", secondary: true }],
    [{ type: "bar" }, { type: "column", secondary: true }],
    [{ type: "column" }, { type: "bar", secondary: true }],
  ].forEach((kinds) => {
    const series = kinds.map((k) => ({
      name: k.type,
      categories: range(0),
      values: range(1),
      ...k,
    }));
    const xml = xmlOf({ type: "combo", series });
    const back = read(xml);
    assert.equal(back.type, "combo");
    assert.deepEqual(
      back.series.map((s) => [s.name, s.type, !!s.secondary]),
      series.map((s) => [s.name, s.type, !!s.secondary])
    );
  });
});

test("points keep their error bars across and up", () => {
  const errorBars = { type: "fixed", value: 2 };
  const xErrorBars = { type: "percentage", value: 10, include: "plus" };
  ["scatter", "bubble"].forEach((type) => {
    const xml = xmlOf({
      type,
      series: [{ name: "p", values: range(1), errorBars, xErrorBars }],
    });
    // the X direction comes first (Excel)
    assert.ok(xml.indexOf('errDir val="x"') < xml.indexOf('errDir val="y"'));
    const back = read(xml).series[0];
    assert.deepEqual(back.errorBars, errorBars, type);
    assert.deepEqual(back.xErrorBars, xErrorBars, type);
  });
});

test("labels of a secondary category axis do not lie on the primary ones", () => {
  const series = [
    { name: "a", type: "column", values: range(1) },
    { name: "b", type: "line", values: range(1), secondary: true },
  ];
  const chartOf = (extra) =>
    xmlOf({
      type: "combo",
      series,
      secondaryCategoryAxis: { visible: true, ...extra },
    });
  const second = (xml) => xml.match(/<c:catAx>.*?<\/c:catAx>/g)[1];
  assert.match(second(chartOf()), /<c:tickLblPos val="high"\/>/);
  assert.deepEqual(read(chartOf()).secondaryCategoryAxis, { visible: true });
  assert.equal(read(chartOf()).secondaryValueAxis, undefined);
  // those that were placed stay so
  const high = { visible: true, labelPosition: "high" };
  assert.deepEqual(read(chartOf(high)).secondaryCategoryAxis, high);
});
