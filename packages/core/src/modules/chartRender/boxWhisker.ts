/** Box-and-whisker charts: a box for the values of a category in a series. */
import { effectsAttr, legacyShadowEffects } from "./effects";
import {
  frameChrome,
  layoutCategoryFrame,
  makeValueAxis,
  tagged,
} from "./frame";
import { pointLabelPlace } from "./marks";
import { barGap, upright, uprightCategories } from "./special";
import { computeBoxStatistics, type BoxStatistics } from "./stats";
import {
  circle,
  dataLabelText,
  escapeXml,
  fillExtra,
  finite,
  LABEL_SIZE,
  line,
  n,
  pushAll,
  rect,
  Rect,
  svgText,
} from "./svg";
import type { ChartRenderModel, ChartRenderSeries, ChartTheme } from "./types";

/** Labels of the points of a box; more are not to be read. */
const MAX_LABELS = 200;

/** The categories of the points, each once, and the points of each. */
export function boxCategories(model: ChartRenderModel) {
  const groups = new Map<string, number[]>();
  const count = Math.max(0, ...model.series.map((s) => s.values.length));
  for (let i = 0; i < count; i += 1) {
    const label = model.categories.length ? (model.categories[i] ?? "") : "1";
    const points = groups.get(label);
    if (points) points.push(i);
    // (rows without anything are no category)
    else if (label || model.series.some((s) => finite(s.values[i])))
      groups.set(label, [i]);
  }
  return groups;
}

/** One value of several that are drawn in the same place. */
function distinct(values: number[], place: (v: number) => number) {
  const seen = new Set<number>();
  return values.filter((v) => {
    const at = Math.round(place(v) * 2);
    if (seen.has(at)) return false;
    seen.add(at);
    return true;
  });
}

export function renderBoxWhisker(
  model: ChartRenderModel,
  area: Rect,
  theme: ChartTheme,
  out: string[]
) {
  const groups = Array.from(boxCategories(model));
  if (!groups.length) return;
  const shown = (s: ChartRenderSeries) => ({
    meanLine: s.box?.meanLine === true,
    meanMarker: s.box?.meanMarker !== false,
    innerPoints: s.box?.innerPoints === true,
    outliers: s.box?.outliers !== false,
  });
  let min = Infinity;
  let max = -Infinity;
  const boxes = model.series.map((s) =>
    groups.map(([, points]) => {
      const box = computeBoxStatistics(
        points.map((i) => (finite(s.values[i]) ? s.values[i] : null)),
        s.box?.quartileMethod
      );
      if (box) {
        const far = shown(s).outliers ? box.outliers : [];
        [box.low, box.high, box.mean, ...far.slice(0, 1), ...far.slice(-1)]
          .filter(finite)
          .forEach((v) => {
            min = Math.min(min, v);
            max = Math.max(max, v);
          });
      }
      return box;
    })
  );
  const code = model.axisFormats?.value;
  const frame = layoutCategoryFrame(area, theme, {
    count: groups.length,
    labels: groups.map(([label]) => label),
    primary: makeValueAxis(
      Number.isFinite(min) ? min : 0,
      Number.isFinite(max) ? max : 1,
      upright(model.valueAxis),
      false,
      code
    ),
    categoryAxis: uprightCategories(model.categoryAxisOptions),
    ...frameChrome(model),
  });
  out.push(...frame.pre);
  const gap = barGap(model, 1);
  const slot = frame.band / (model.series.length + gap);
  // boxes side by side do not touch
  const width = Math.max(1, slot * (model.series.length > 1 ? 0.88 : 1));
  const labelled: ChartRenderModel = {
    ...model,
    dataLabelOptions: {
      ...model.dataLabelOptions,
      numberFormat: model.dataLabelOptions?.numberFormat ?? code,
    },
  };
  const dataLabels: string[] = [];

  model.series.forEach((s, si) => {
    const parts: string[] = [];
    const show = shown(s);
    const pen = s.outline ?? theme.text;
    const radius = Math.min(3, width / 4);
    const means: string[] = [];
    const drawBox = (box: BoxStatistics, g: number) => {
      const x = frame.bandStart(g) + (gap / 2 + si + 0.5) * slot;
      const y = (v: number) => frame.vPos(v);
      const across = (v: number, w: number) =>
        parts.push(line(x - w / 2, y(v), x + w / 2, y(v), pen, 1));
      parts.push(line(x, y(box.high), x, y(box.q3), pen, 1));
      parts.push(line(x, y(box.q1), x, y(box.low), pen, 1));
      across(box.high, width / 2);
      across(box.low, width / 2);
      const body: Rect = {
        x: x - width / 2,
        y: Math.min(y(box.q1), y(box.q3)),
        width,
        height: Math.max(1, Math.abs(y(box.q1) - y(box.q3))),
      };
      parts.push(
        rect(
          body,
          s.color,
          fillExtra({
            ...model.style,
            seriesOutline: s.outline === null ? undefined : pen,
          })
        )
      );
      across(box.median, width);
      if (show.innerPoints)
        distinct(box.inner, y).forEach((v) =>
          parts.push(circle(x, y(v), radius * 0.7, pen))
        );
      if (show.outliers)
        distinct(box.outliers, y).forEach((v) =>
          parts.push(circle(x, y(v), radius, s.color))
        );
      const my = y(box.mean);
      if (show.meanMarker)
        parts.push(
          `<path d="M${n(x - radius)} ${n(my - radius)}L${n(x + radius)} ${n(
            my + radius
          )}M${n(x - radius)} ${n(my + radius)}L${n(x + radius)} ${n(
            my - radius
          )}" fill="none" stroke="${escapeXml(pen)}" stroke-width="1"/>`
        );
      means.push(`${n(x)},${n(my)}`);
      if (!model.dataLabels) return;
      const position = model.dataLabelOptions?.position;
      const usual = !position || position === "auto" ? "right" : position;
      const label = (v: number, at: typeof usual) => {
        const place = pointLabelPlace(
          x,
          y(v),
          at,
          at === "right" || at === "left" ? width / 2 + 3 : 5
        );
        dataLabels.push(
          svgText(
            place.x,
            place.y,
            dataLabelText(labelled, { ...s, labels: undefined }, -1, v, {
              category: groups[g][0],
            }),
            {
              size: LABEL_SIZE,
              fill: theme.text,
              anchor: place.anchor,
              baseline: place.baseline,
              family: theme.fontFamily,
            }
          )
        );
      };
      [
        box.low,
        box.q1,
        box.median,
        box.q3,
        box.high,
        ...(show.outliers ? box.outliers : []),
      ]
        .slice(0, MAX_LABELS)
        .forEach((v) => label(v, usual));
      // the mean is mostly near the median: on the other side
      if (show.meanMarker)
        label(box.mean, usual === "right" ? "left" : "right");
    };
    boxes[si].forEach((box, g) => box && drawBox(box, g));
    if (show.meanLine && means.length > 1)
      parts.push(
        `<polyline points="${means.join(" ")}" fill="none" stroke="${escapeXml(
          s.color
        )}" stroke-width="1.5"/>`
      );
    out.push(
      tagged(
        `series:${s.index ?? si}`,
        parts,
        effectsAttr(s.effects ?? (s.shadow ? legacyShadowEffects() : null))
      )
    );
  });
  pushAll(out, frame.post);
  pushAll(out, dataLabels);
}
