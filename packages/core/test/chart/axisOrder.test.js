import {
  insertChart,
  pasteChart,
  renderChartSvg,
  resolveChartModel,
  setChartSource,
  setChartType,
  switchChartRowColumn,
} from "../../src";

const draw = (extra) =>
  renderChartSvg(
    {
      type: "column",
      legend: "none",
      categories: ["aa", "bb", "cc", "dd"],
      series: [{ name: "s", color: "#000001", values: [1, 2, 3, 4] }],
      ...extra,
    },
    400,
    300
  );
const attrs = (text) =>
  Object.fromEntries(
    Array.from(text.matchAll(/([\w-]+)="([^"]*)"/g)).map((m) => [
      m[1],
      Number.isNaN(Number(m[2])) ? m[2] : Number(m[2]),
    ])
  );
const plotOf = (svg) => {
  const p = attrs(/<rect[^>]*data-chart-el="plotArea"/.exec(svg)[0]);
  return { ...p, right: p.x + p.width, bottom: p.y + p.height };
};
const barsOf = (svg, color = "#000001") =>
  Array.from(svg.matchAll(/<rect [^>]*>/g))
    .map((m) => attrs(m[0]))
    .filter((r) => r.fill === color);
const labelOf = (svg, text) =>
  attrs(
    new RegExp(`<text ([^>]*)>(?:<title>[^<]*</title>)?${text}<`).exec(svg)[1]
  );
const group = (svg, el) =>
  new RegExp(`<g data-chart-el="${el}"[^>]*>(.*?)</g>`, "s").exec(svg)?.[1] ??
  "";
const linesOf = (svg, el) =>
  Array.from(group(svg, el).matchAll(/<line [^>]*>/g)).map((m) => attrs(m[0]));

test("categories in reverse order run from the right, with the values there", () => {
  const svg = draw({ categoryAxisOptions: { reversed: true } });
  const bars = barsOf(svg);
  expect(bars[0].x).toBeGreaterThan(bars[3].x);
  expect(bars[0].height).toBeLessThan(bars[3].height);
  expect(labelOf(svg, "aa").x).toBeCloseTo(bars[0].x + bars[0].width / 2, 0);
  // the value axis crosses at the first category
  expect(labelOf(svg, "4").x).toBeGreaterThan(plotOf(svg).right);
  expect(labelOf(draw({}), "4").x).toBeLessThan(plotOf(draw({})).x);
});

test("a bar chart in reverse order starts at the top, values above", () => {
  const svg = draw({ type: "bar", categoryAxisOptions: { reversed: true } });
  expect(barsOf(svg)[0].y).toBeLessThan(barsOf(svg)[3].y);
  expect(labelOf(svg, "aa").y).toBeLessThan(labelOf(svg, "dd").y);
  expect(labelOf(svg, "4").y).toBeLessThan(plotOf(svg).y);
});

test("the bars of a category are mirrored with the axis", () => {
  const series = [1, 2].map((i) => ({
    name: "s",
    color: `#00000${i}`,
    values: [1, 2],
  }));
  const reversed = { categoryAxisOptions: { reversed: true } };
  const svg = draw({ series, ...reversed });
  expect(barsOf(svg)[0].x).toBeGreaterThan(barsOf(svg, "#000002")[0].x);
  const bar = draw({ series, type: "bar", ...reversed });
  expect(barsOf(bar)[0].y).toBeLessThan(barsOf(bar, "#000002")[0].y);
});

test("values in reverse order hang from the category axis at the top", () => {
  const svg = draw({ valueAxis: { reversed: true }, dataLabels: true });
  const plot = plotOf(svg);
  barsOf(svg).forEach((b) => expect(b.y).toBeCloseTo(plot.y, 1));
  expect(labelOf(svg, "aa").y).toBeLessThan(plot.y);
  // data labels are past the end of the bar
  const first = barsOf(svg)[0];
  expect(svg).toContain(
    `y="${Number((first.y + first.height + 10).toFixed(2))}"`
  );
});

test("bars start where the category axis crosses", () => {
  const svg = draw({ valueAxis: { crossesAt: 2.5 } });
  const [line] = linesOf(svg, "categoryAxis");
  const bars = barsOf(svg);
  expect(bars[0].y).toBeCloseTo(line.y1, 1);
  expect(bars[3].y + bars[3].height).toBeCloseTo(line.y1, 1);
  const top = draw({ valueAxis: { crosses: "max" } });
  expect(linesOf(top, "categoryAxis")[0].y1).toBeCloseTo(plotOf(top).y, 1);
  expect(labelOf(top, "aa").y).toBeLessThan(plotOf(top).y);
  const low = draw({
    valueAxis: { crosses: "min" },
    series: [{ name: "s", color: "#000001", values: [-3, 2] }],
  });
  expect(linesOf(low, "categoryAxis")[0].y1).toBeCloseTo(plotOf(low).bottom, 1);
});

test("the value axis crosses at a category or at the last one", () => {
  const right = draw({ categoryAxisOptions: { crosses: "max" } });
  expect(labelOf(right, "4").x).toBeGreaterThan(plotOf(right).right);
  expect(barsOf(right)[0].x).toBeLessThan(barsOf(right)[3].x);
  // before the third of four categories
  const svg = draw({ categoryAxisOptions: { crossesAt: 3 } });
  const plot = plotOf(svg);
  expect(linesOf(svg, "valueAxis")[0].x1).toBeCloseTo(
    plot.x + plot.width / 2,
    1
  );
  // reversed and crossing at the end: back at the left
  const both = draw({
    categoryAxisOptions: { reversed: true, crosses: "max" },
  });
  expect(labelOf(both, "4").x).toBeLessThan(plotOf(both).x);
});

test("a secondary axis changes sides with the value axis", () => {
  const svg = draw({
    series: [
      { name: "a", color: "#000001", values: [1, 2] },
      { name: "b", color: "#000002", values: [700, 800], secondary: true },
    ],
    categoryAxisOptions: { reversed: true },
    secondaryValueAxis: { reversed: true },
  });
  const plot = plotOf(svg);
  expect(labelOf(svg, "800").x).toBeLessThan(plot.x);
  barsOf(svg, "#000002").forEach((b) => expect(b.y).toBeCloseTo(plot.y, 1));
  barsOf(svg).forEach((b) =>
    expect(b.y + b.height).toBeCloseTo(plot.bottom, 1)
  );
});

const points = (svg) =>
  /<path d="([^"]*)" fill="none"/
    .exec(svg)[1]
    .split(/(?=[ML])/)
    .map((p) => p.slice(1).trim().split(" ").map(Number));

test("the value axis crosses on the categories or between them", () => {
  const line = (crossBetween) =>
    draw({ type: "line", categoryAxisOptions: { crossBetween } });
  const on = line("midCat");
  expect(points(on)[0][0]).toBeCloseTo(plotOf(on).x, 1);
  expect(points(on)[3][0]).toBeCloseTo(plotOf(on).right, 1);
  expect(line("between")).toBe(draw({ type: "line" }));
  const area = (extra) => draw({ type: "area", ...extra });
  expect(area({ categoryAxisOptions: { crossBetween: "midCat" } })).toBe(
    area({})
  );
  expect(area({ categoryAxisOptions: { crossBetween: "between" } })).not.toBe(
    area({})
  );
  // the outer halves of the first and last bar are off the plot
  const bars = draw({ categoryAxisOptions: { crossBetween: "midCat" } });
  const [first, second, , last] = barsOf(bars);
  expect(first.x).toBeCloseTo(plotOf(bars).x, 1);
  expect(first.width).toBeCloseTo(second.width / 2, 1);
  expect(last.x + last.width).toBeCloseTo(plotOf(bars).right, 1);
});

test("scatter charts reverse and cross both axes", () => {
  const scatter = (extra) =>
    draw({
      type: "scatter",
      categories: [],
      series: [
        { name: "s", color: "#000001", xValues: [0, 5, 10], values: [2, 4, 8] },
      ],
      ...extra,
    });
  const xs = (svg) =>
    Array.from(svg.matchAll(/<circle [^>]*>/g)).map((m) => attrs(m[0]));
  const plain = xs(scatter({}));
  const svg = scatter({
    categoryAxisOptions: { reversed: true },
    valueAxis: { reversed: true },
  });
  const both = xs(svg);
  expect(plain[0].cx).toBeLessThan(plain[2].cx);
  expect(both[0].cx).toBeGreaterThan(both[2].cx);
  expect(both[0].cy).toBeLessThan(both[2].cy);
  expect(labelOf(svg, "8").x).toBeGreaterThan(plotOf(svg).right);
  const crossed = scatter({
    categoryAxisOptions: { crossesAt: 5 },
    valueAxis: { crossesAt: 4 },
  });
  const middle = xs(crossed)[1];
  expect(linesOf(crossed, "valueAxis")[0].x1).toBeCloseTo(middle.cx, 1);
  expect(linesOf(crossed, "categoryAxis")[0].y1).toBeCloseTo(middle.cy, 1);
});

test("minor gridlines stand a minor unit apart", () => {
  const minor = (valueAxis) =>
    linesOf(draw({ minorGridlines: true, valueAxis }), "minorGridlines");
  const axis = { min: 0, max: 4, majorUnit: 2 };
  expect(minor(axis)).toHaveLength(2);
  const lines = minor({ ...axis, minorUnit: 0.5 });
  expect(lines).toHaveLength(6);
  const plot = plotOf(draw({ valueAxis: axis }));
  expect(lines[0].y1 - lines[1].y1).toBeCloseTo(plot.height / 8, 1);
  expect(minor({ ...axis, minorUnit: 2 })).toHaveLength(0);
  // a unit far too small does not draw lines without end
  expect(minor({ ...axis, minorUnit: 1e-9 }).length).toBeLessThan(2000);
});

test("bar charts draw the first series at the bottom, the legend matches", () => {
  const series = [1, 2, 3].map((i) => ({
    name: `n${i}`,
    color: `#00000${i}`,
    values: [i, 2],
    errorBars: { type: "fixed", value: 1 },
  }));
  const seen = (extra) => {
    const svg = draw({ type: "bar", series, legend: "right", ...extra });
    const legend = group(svg, "legend");
    const top = (find) =>
      ["1", "2", "3"].sort((a, b) => find(a) - find(b)).join("");
    return {
      svg,
      bars: top(
        (i) => barsOf(group(svg, `series:${i - 1}`), `#00000${i}`)[0].y
      ),
      legend: top((i) => labelOf(legend, `n${i}`).y),
    };
  };
  const plain = seen({ dataLabels: true });
  expect([plain.bars, plain.legend]).toEqual(["321", "321"]);
  // labels and error bars are at their bars
  const bar = barsOf(plain.svg, "#000003")[0];
  expect(plain.svg).toContain(
    `y="${Number((bar.y + bar.height / 2).toFixed(2))}"`
  );
  const reversed = seen({ categoryAxisOptions: { reversed: true } });
  expect([reversed.bars, reversed.legend]).toEqual(["123", "123"]);
  // stacked bars run from the left, as does the legend
  const stacked = { grouping: "stacked" };
  expect(seen(stacked).legend).toBe("123");
  expect(seen({ ...stacked, valueAxis: { reversed: true } }).legend).toBe(
    "321"
  );
  // below the chart Excel lists clustered bars the same way
  const below = (extra) => {
    const svg = draw({ type: "bar", series, legend: "bottom", ...extra });
    return labelOf(group(svg, "legend"), "n1").x <
      labelOf(group(svg, "legend"), "n3").x
      ? "123"
      : "321";
  };
  expect(below({})).toBe("321");
  expect(below({ categoryAxisOptions: { reversed: true } })).toBe("123");
  expect(below(stacked)).toBe("123");
});

test("stacked areas reach to the axis, stacked bars start at zero", () => {
  const series = [1, 2].map((i) => ({
    name: "s",
    color: `#00000${i}`,
    values: [2, 3],
  }));
  const extra = { series, grouping: "stacked", valueAxis: { crosses: "max" } };
  const svg = draw({ type: "area", ...extra });
  const [points] = /<polygon points="([^"]*)"/.exec(svg).slice(1);
  const last = points.split(" ").pop().split(",")[1];
  expect(Number(last)).toBeCloseTo(plotOf(svg).y, 1);
  const bars = draw(extra);
  expect(barsOf(bars)[0].y + barsOf(bars)[0].height).toBeCloseTo(
    plotOf(bars).bottom,
    1
  );
});

test("a radar chart in reverse order has its lowest value outside", () => {
  const r = (extra) => {
    const svg = draw({ type: "radar", ...extra });
    const dots = Array.from(svg.matchAll(/<circle [^>]*>/g)).map((m) =>
      attrs(m[0])
    );
    return Math.hypot(dots[0].cx - 200, dots[0].cy - dots[1].cy);
  };
  expect(r({ valueAxis: { reversed: true } })).toBeGreaterThan(r({}));
});

test("a data table keeps its columns under their bars", () => {
  const svg = draw({
    dataTable: {},
    categoryAxisOptions: { reversed: true },
  });
  const [first] = barsOf(svg);
  expect(labelOf(group(svg, "dataTable"), "aa").x).toBeCloseTo(
    first.x + first.width / 2,
    0
  );
});

const cell = (v) => ({ v, m: String(v), ct: { fa: "General", t: "n" } });

test("the settings stay when the chart is edited and copied", () => {
  const ctx = {
    currentSheetId: "1",
    allowEdit: true,
    config: {},
    luckysheetfile: [
      {
        id: "1",
        name: "S",
        config: {},
        data: [
          [cell(1), cell(2), cell(3)],
          [cell(4), cell(5), cell(6)],
          [cell(7), cell(8), cell(9)],
        ],
      },
    ],
  };
  const range = { sheetId: "1", row: [0, 2], column: [0, 2] };
  const { id } = insertChart(ctx, { type: "line", range });
  const live = () => ctx.luckysheetfile[0].charts[0];
  const settings = {
    valueAxis: { reversed: true, crosses: "max", minorUnit: 2 },
    categoryAxisOptions: {
      reversed: true,
      crossesAt: 2,
      crossBetween: "midCat",
    },
  };
  Object.assign(live(), settings);
  setChartSource(ctx, id, range);
  switchChartRowColumn(ctx, id);
  setChartType(ctx, id, "bar");
  expect(live()).toMatchObject(settings);
  const copy = pasteChart(ctx, live());
  expect(copy).toMatchObject(settings);
  expect(resolveChartModel(ctx, copy)).toMatchObject(settings);
});
