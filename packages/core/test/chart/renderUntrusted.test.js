// Chart models hold strings from imported files and other users: whatever
// they say, the SVG stays the renderer's own markup.
import { CHART_TYPES, renderChartSvg } from "../../src";

const EVIL = '"/><img src=x onerror=alert(1)>';
const effects = {
  shadow: { kind: "outer", dir: 45, dist: 3, blur: 4, color: EVIL },
  glow: { color: EVIL, size: 5 },
  reflection: { size: 0.5, dist: 0 },
};
const format = {
  fill: EVIL,
  line: EVIL,
  lineWidth: EVIL,
  text: EVIL,
  textOutline: EVIL,
  effects,
  textEffects: effects,
};

test.each(CHART_TYPES)("%s: no string of the model becomes markup", (type) => {
  const series = {
    name: EVIL,
    color: EVIL,
    outline: EVIL,
    pointColors: [EVIL, EVIL, EVIL],
    pointOutlines: { 0: EVIL },
    effects,
    values: [1, 2, 3],
    xValues: [1, 2, 3],
    sizes: [1, 2, 3],
    labels: [EVIL, EVIL, EVIL],
    trendlines: [
      { type: "linear", name: EVIL, color: EVIL, displayEquation: true },
    ],
    errorBars: { type: "fixed", value: 1, color: EVIL },
  };
  const svg = renderChartSvg(
    {
      type,
      title: EVIL,
      categoryAxisTitle: EVIL,
      valueAxisTitle: EVIL,
      secondaryValueAxisTitle: EVIL,
      dataLabels: true,
      dataLabelOptions: { showSeriesName: true, separator: EVIL },
      dataTable: { legendKeys: true },
      categories: [EVIL, EVIL, EVIL],
      series: [series, { ...series, secondary: true }, series, series],
      formats: Object.fromEntries(
        [
          "chartArea",
          "plotArea",
          "title",
          "legend",
          "categoryAxis",
          "valueAxis",
          "categoryAxisTitle",
          "valueAxisTitle",
          "majorGridlines",
        ].map((key) => [key, format])
      ),
    },
    480,
    320
  );
  expect(svg).not.toContain("<img");
  const host = document.createElement("div");
  host.innerHTML = svg;
  expect(host.children).toHaveLength(1);
  expect(host.querySelector("img, script, [onerror]")).toBeNull();
});
