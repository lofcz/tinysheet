// Chart parts as other programs write them: defaults of absent attributes,
// colours, labels, titles and axes (ECMA-376 §21.2).
import assert from "node:assert/strict";
import { test } from "node:test";
import { importChartXml } from "../dist/index.js";

const VALUES =
  '<c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numLit></c:val>';
const AXES =
  '<c:catAx><c:axId val="1"/></c:catAx><c:valAx><c:axId val="2"/></c:valAx>';

const read = ({
  type = "barChart",
  group = "",
  series = `<c:ser>${VALUES}</c:ser>`,
  axes = AXES,
  chart = "",
  theme,
} = {}) =>
  importChartXml(
    `<c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea><c:${type}>${series}${group}<c:axId val="1"/><c:axId val="2"/></c:${type}>${axes}</c:plotArea>${chart}</c:chart></c:chartSpace>`,
    { resolveRange: () => null, theme }
  );

test("a flag without a value is on, and may say true or false", () => {
  const c = read({
    group: "<c:varyColors/><c:dLbls><c:showVal/></c:dLbls>",
    axes: '<c:catAx><c:axId val="1"/><c:delete/></c:catAx><c:valAx><c:axId val="2"/><c:delete val="false"/><c:numFmt formatCode="0.0" sourceLinked="false"/></c:valAx>',
    chart:
      '<c:title><c:tx><c:rich><a:p><a:r><a:t>T</a:t></a:r></a:p></c:rich></c:tx><c:overlay/></c:title><c:plotVisOnly val="false"/>',
  });
  assert.deepEqual(c.axes, { category: false });
  assert.equal(c.varyColors, true);
  assert.equal(c.dataLabels, true);
  assert.equal(c.titleOverlay, true);
  assert.equal(c.plotVisibleOnly, false);
  assert.deepEqual(c.valueAxis, { numberFormat: "0.0", sourceLinked: false });
});

test("dispBlanksAs without a value is zero", () => {
  assert.equal(read({ chart: "<c:dispBlanksAs/>" }).displayBlanksAs, "zero");
  assert.equal(read().displayBlanksAs, undefined);
});

test("a single series names the chart when its title was not deleted", () => {
  const one = `<c:ser><c:tx><c:v>Sales</c:v></c:tx>${VALUES}</c:ser>`;
  const kept = '<c:autoTitleDeleted val="0"/>';
  assert.equal(read({ series: one, chart: kept }).title, "Sales");
  assert.equal(read({ series: one + one, chart: kept }).title, undefined);
  assert.equal(
    read({ series: one, chart: '<c:autoTitleDeleted val="1"/>' }).title,
    undefined
  );
});

test("labels set on the series keep their parts, place and format", () => {
  const labels =
    '<c:dLbls><c:numFmt formatCode="0.0%" sourceLinked="0"/><c:dLblPos val="inEnd"/><c:showVal val="0"/><c:showPercent val="1"/></c:dLbls>';
  const c = read({
    type: "pieChart",
    series: `<c:ser>${labels}${VALUES}</c:ser>`,
    group: '<c:dLbls><c:showVal val="1"/></c:dLbls>',
  });
  assert.equal(c.dataLabels, true);
  assert.deepEqual(c.dataLabelOptions, {
    showValue: false,
    showPercent: true,
    position: "insideEnd",
    numberFormat: "0.0%",
  });
});

test("the category axis is the one of the primary group", () => {
  const c = read({
    type: "lineChart",
    axes: '<c:valAx><c:axId val="2"/></c:valAx><c:dateAx><c:axId val="1"/></c:dateAx><c:catAx><c:axId val="3"/><c:delete val="1"/></c:catAx>',
  });
  assert.equal(c.axes, undefined);
});

const fill = (color) => `<a:solidFill>${color}</a:solidFill>`;
const colored = (color, theme) =>
  read({
    series: `<c:ser><c:spPr>${fill(color)}</c:spPr>${VALUES}</c:ser>`,
    theme,
  }).series[0].color;

test("series colours are read with their transforms and the theme", () => {
  const darker =
    '<a:schemeClr val="accent1"><a:lumMod val="75000"/></a:schemeClr>';
  assert.equal(colored(darker), "#2F5597");
  assert.equal(
    colored('<a:schemeClr val="accent1"/>', { accent1: "C00000" }),
    "#C00000"
  );
  assert.equal(
    colored('<a:sysClr val="windowText" lastClr="112233"/>'),
    "#112233"
  );
  assert.equal(colored('<a:prstClr val="red"/>'), "#FF0000");
  assert.equal(colored('<a:srgbClr val="not a colour"/>'), undefined);
});

const effects = (list) =>
  read({
    series: `<c:ser><c:spPr><a:effectLst>${list}</a:effectLst></c:spPr>${VALUES}</c:ser>`,
  }).series[0].effects;

test("an effect's colour is opaque without an alpha", () => {
  const { shadow } = effects(
    '<a:outerShdw dist="25400" dir="2700000"><a:prstClr val="blue"/></a:outerShdw>'
  );
  assert.equal(shadow.color, "#0000FF");
  assert.equal(shadow.transparency, 0);
  const { glow } = effects(
    '<a:glow rad="63500"><a:schemeClr val="accent2"><a:alpha val="40000"/></a:schemeClr></a:glow>'
  );
  assert.deepEqual(glow, { color: "#ED7D31", size: 5 });
  assert.equal(
    effects('<a:reflection stA="80000" endPos="50000"/>').reflection
      .transparency,
    0.2
  );
});
