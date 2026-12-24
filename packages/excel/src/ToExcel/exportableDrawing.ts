/**
 * Charts and shapes as their writers can rely on them (see exportableSheet):
 * a setting DrawingML has no value for is left out, so that the default
 * applies, a number beyond the limits of the schema is brought within them.
 */
import { namedChartRange } from "@lofcz/tinysheet-core";
import { MAX_COL, MAX_ROW } from "../common/formulaText";
import {
  area,
  bounded,
  isCell,
  isIndex,
  mapList,
  mapRecord,
  patched,
  text,
  whole,
} from "./exportableValues";

/** Far beyond the grid, well within a DrawingML coordinate. */
const MAX_DRAWING_PX = 100_000_000;
/** ST_LineWidth, 1584 pt, in pixels. */
const MAX_LINE_PX = 2112;
const MAX_INT = 2_147_483_647;

/** ST_ShapeType */
const SHAPE_PRESETS = new Set(
  `
  line lineInv triangle rtTriangle rect diamond parallelogram trapezoid
  nonIsoscelesTrapezoid pentagon hexagon heptagon octagon decagon
  dodecagon star4 star5 star6 star7 star8 star10 star12 star16 star24
  star32 roundRect round1Rect round2SameRect round2DiagRect snipRoundRect
  snip1Rect snip2SameRect snip2DiagRect plaque ellipse teardrop homePlate
  chevron pieWedge pie blockArc donut noSmoking rightArrow leftArrow
  upArrow downArrow stripedRightArrow notchedRightArrow bentUpArrow
  leftRightArrow upDownArrow leftUpArrow leftRightUpArrow quadArrow
  leftArrowCallout rightArrowCallout upArrowCallout downArrowCallout
  leftRightArrowCallout upDownArrowCallout quadArrowCallout bentArrow
  uturnArrow circularArrow leftCircularArrow leftRightCircularArrow
  curvedRightArrow curvedLeftArrow curvedUpArrow curvedDownArrow
  swooshArrow cube can lightningBolt heart sun moon smileyFace
  irregularSeal1 irregularSeal2 foldedCorner bevel frame halfFrame corner
  diagStripe chord arc leftBracket rightBracket leftBrace rightBrace
  bracketPair bracePair straightConnector1 bentConnector2 bentConnector3
  bentConnector4 bentConnector5 curvedConnector2 curvedConnector3
  curvedConnector4 curvedConnector5 callout1 callout2 callout3
  accentCallout1 accentCallout2 accentCallout3 borderCallout1
  borderCallout2 borderCallout3 accentBorderCallout1 accentBorderCallout2
  accentBorderCallout3 wedgeRectCallout wedgeRoundRectCallout
  wedgeEllipseCallout cloudCallout cloud ribbon ribbon2 ellipseRibbon
  ellipseRibbon2 leftRightRibbon verticalScroll horizontalScroll wave
  doubleWave plus flowChartProcess flowChartDecision flowChartInputOutput
  flowChartPredefinedProcess flowChartInternalStorage flowChartDocument
  flowChartMultidocument flowChartTerminator flowChartPreparation
  flowChartManualInput flowChartManualOperation flowChartConnector
  flowChartPunchedCard flowChartPunchedTape flowChartSummingJunction
  flowChartOr flowChartCollate flowChartSort flowChartExtract
  flowChartMerge flowChartOfflineStorage flowChartOnlineStorage
  flowChartMagneticTape flowChartMagneticDisk flowChartMagneticDrum
  flowChartDisplay flowChartDelay flowChartAlternateProcess
  flowChartOffpageConnector actionButtonBlank actionButtonHome
  actionButtonHelp actionButtonInformation actionButtonForwardNext
  actionButtonBackPrevious actionButtonEnd actionButtonBeginning
  actionButtonReturn actionButtonDocument actionButtonSound
  actionButtonMovie gear6 gear9 funnel mathPlus mathMinus mathMultiply
  mathDivide mathEqual mathNotEqual cornerTabs squareTabs plaqueTabs
  chartX chartStar chartPlus
  `.match(/\S+/g)
);

/** ST_BevelPresetType */
const BEVELS =
  "relaxedInset circle slope cross angle softRound convex coolSlant divot riblet hardEdge artDeco".split(
    " "
  );

/** ST_PresetCameraType */
const CAMERAS = `
  legacyObliqueTopLeft legacyObliqueTop legacyObliqueTopRight
  legacyObliqueLeft legacyObliqueFront legacyObliqueRight
  legacyObliqueBottomLeft legacyObliqueBottom legacyObliqueBottomRight
  legacyPerspectiveTopLeft legacyPerspectiveTop legacyPerspectiveTopRight
  legacyPerspectiveLeft legacyPerspectiveFront legacyPerspectiveRight
  legacyPerspectiveBottomLeft legacyPerspectiveBottom
  legacyPerspectiveBottomRight orthographicFront isometricTopUp
  isometricTopDown isometricBottomUp isometricBottomDown isometricLeftUp
  isometricLeftDown isometricRightUp isometricRightDown
  isometricOffAxis1Left isometricOffAxis1Right isometricOffAxis1Top
  isometricOffAxis2Left isometricOffAxis2Right isometricOffAxis2Top
  isometricOffAxis3Left isometricOffAxis3Right isometricOffAxis3Bottom
  isometricOffAxis4Left isometricOffAxis4Right isometricOffAxis4Bottom
  obliqueTopLeft obliqueTop obliqueTopRight obliqueLeft obliqueRight
  obliqueBottomLeft obliqueBottom obliqueBottomRight perspectiveFront
  perspectiveLeft perspectiveRight perspectiveAbove perspectiveBelow
  perspectiveAboveLeftFacing perspectiveAboveRightFacing
  perspectiveContrastingLeftFacing perspectiveContrastingRightFacing
  perspectiveHeroicLeftFacing perspectiveHeroicRightFacing
  perspectiveHeroicExtremeLeftFacing perspectiveHeroicExtremeRightFacing
  perspectiveRelaxed perspectiveRelaxedModerately
  `.match(/\S+/g)!;

/** The value to write; undefined leaves the setting out. */
type Setting = (value: any) => any;

const number =
  (min: number, max: number, fallback?: number): Setting =>
  (value) => {
    const next = bounded(value, min, max) ?? fallback;
    return next === Number(value) && typeof value === "number" ? value : next;
  };

const integer =
  (min: number, max: number, fallback?: number): Setting =>
  (value) =>
    whole(value, min, max) ?? fallback;

const choice =
  (values: string[], fallback?: string): Setting =>
  (value) =>
    values.includes(value) ? value : fallback;

const string: Setting = (value) => text(value) ?? undefined;

/** null says none. */
const color: Setting = (value) =>
  value === null || typeof value === "string" ? value : undefined;

const list =
  (item: Setting): Setting =>
  (value) =>
    Array.isArray(value) ? mapList(value, item) : undefined;

/** The settings an object has; those named in `needed` it always has. */
const object =
  (settings: Record<string, Setting>, needed: string[] = []): Setting =>
  (value) => {
    if (value === null) return value;
    if (typeof value !== "object" || Array.isArray(value)) return undefined;
    const patch: Record<string, any> = {};
    Object.entries(settings).forEach(([key, setting]) => {
      if (value[key] !== undefined || needed.includes(key))
        patch[key] = setting(value[key]);
    });
    return patched(value, patch);
  };

const each =
  (setting: Setting): Setting =>
  (value) =>
    value && typeof value === "object" ? mapRecord(value, setting) : undefined;

/* ------------------------------------------------------------------ */

const DOUBLE = Number.MAX_VALUE;
const share = number(0, 1);
const points = number(0, 1584);
const lineWidth = number(0, MAX_LINE_PX);
const counts = list((value) => (isIndex(value, MAX_ROW) ? value : null));

const effects = object({
  shadow: object(
    {
      kind: choice(["outer", "inner", "perspective"], "outer"),
      dir: (value) =>
        (((bounded(value, -MAX_INT, MAX_INT) ?? 0) % 360) + 360) % 360,
      dist: number(0, 1584, 0),
      blur: number(0, 1584, 0),
      color,
      transparency: share,
      scaleY: number(-100, 100),
      skewX: number(-89, 89),
    },
    ["kind", "dir", "dist", "blur"]
  ),
  glow: object({ color, size: number(0, 1584, 0), transparency: share }, [
    "size",
  ]),
  softEdges: points,
  bevel: object(
    { preset: choice(BEVELS, "circle"), width: points, height: points },
    ["preset"]
  ),
  rotation3d: choice(CAMERAS),
  reflection: object({ size: share, dist: points, transparency: share }),
});

/* ---- shapes ------------------------------------------------------ */

const DASHES = [
  "solid",
  "dash",
  "dot",
  "dashDot",
  "lgDash",
  "sysDash",
  "sysDot",
];
const arrowHead = choice([
  "none",
  "triangle",
  "arrow",
  "stealth",
  "diamond",
  "oval",
]);

const run = {
  color: string,
  size: number(1, 4000),
  font: string,
};

const shapeLook = {
  id: string,
  name: string,
  alt: string,
  prst: (value: any) => (SHAPE_PRESETS.has(value) ? value : "rect"),
  adj: each(number(-MAX_INT, MAX_INT)),
  // an angle in DrawingML is an int of 60,000ths of a degree
  rot: (value: any) => {
    const angle = bounded(value, -MAX_INT, MAX_INT);
    return angle !== undefined && Math.abs(angle) >= 21600
      ? angle % 360
      : angle;
  },
  fill: object({ color: string, transparency: share }),
  line: object(
    {
      color: string,
      width: number(0, MAX_LINE_PX, 1),
      dash: choice(DASHES),
      head: arrowHead,
      tail: arrowHead,
    },
    ["width"]
  ),
  text: object(
    {
      paragraphs: (value: any) =>
        mapList(
          Array.isArray(value) ? value : [],
          object(
            {
              runs: (runs: any) =>
                mapList(
                  Array.isArray(runs) ? runs : [],
                  object({ ...run, text: (t) => text(t) ?? "" }, ["text"])
                ),
              align: choice(["l", "ctr", "r", "just"]),
            },
            ["runs"]
          )
        ),
      anchor: choice(["t", "ctr", "b"]),
      defaults: object(run),
    },
    ["paragraphs"]
  ),
};

const drawingPx = number(0, MAX_DRAWING_PX, 0);
const BOX = {
  left: drawingPx,
  top: drawingPx,
  width: drawingPx,
  height: drawingPx,
};

const corner = object({ dx: drawingPx, dy: drawingPx }, ["dx", "dy"]);

/** A corner of a drawing, on the last cell when it is beyond the grid. */
function anchorCorner(value: any) {
  if (!Number.isInteger(value?.r) || !Number.isInteger(value?.c)) return null;
  if (value.r < 0 || value.c < 0) return null;
  return corner(
    patched(value, {
      r: Math.min(value.r, MAX_ROW - 1),
      c: Math.min(value.c, MAX_COL - 1),
    })
  );
}

const shapeSettings = object(
  {
    ...shapeLook,
    placement: choice(["oneCell", "absolute"]),
    box: object(BOX, Object.keys(BOX)),
  },
  ["prst"]
);

export function exportableShape(shape: any) {
  if (!shape || typeof shape !== "object") return null;
  const from = anchorCorner(shape.from);
  const to = anchorCorner(shape.to);
  return from && to ? shapeSettings(patched(shape, { from, to })) : null;
}

/** The place and size of a picture or a chart. */
export function drawingBox(item: any) {
  return item && typeof item === "object" ? object(BOX)(item) : null;
}

/* ---- charts ------------------------------------------------------ */

/** A reference; null is one that was deleted (#REF!). */
const reference: Setting = (value) => {
  // a defined name in place of the cells
  if (typeof value?.name === "string" && value.name)
    return namedChartRange(
      value.name,
      typeof value.sheetId === "string" ? value.sheetId : ""
    );
  const range = value && area(value);
  if (!range) return null;
  return range.areas === undefined
    ? range
    : patched(range, { areas: mapList<any>(range.areas, area) });
};

const above =
  (min: number, max = DOUBLE): Setting =>
  (value) =>
    typeof value === "number" && value >= min && value <= max
      ? value
      : undefined;
const positive = above(Number.MIN_VALUE);
const any = number(-DOUBLE, DOUBLE);

const labelPosition = choice(["nextTo", "low", "high", "none"]);

const scale = {
  min: any,
  max: any,
  majorUnit: positive,
  minorUnit: positive,
  logBase: above(2, 1000),
};

const valueAxis = object({
  ...scale,
  crosses: choice(["min", "max"]),
  crossesAt: any,
  labelPosition,
  numberFormat: string,
});

const timeUnit = choice(["days", "months", "years"]);

const categoryAxis = {
  crosses: choice(["min", "max"]),
  crossesAt: any,
  crossBetween: choice(["between", "midCat"]),
  labelPosition,
  labelInterval: integer(1, MAX_ROW),
  date: object({
    baseUnit: timeUnit,
    majorUnit: positive,
    majorTimeUnit: timeUnit,
    minorUnit: positive,
    minorTimeUnit: timeUnit,
    min: any,
    max: any,
  }),
};

const marker = object({
  symbol: choice([
    "circle",
    "square",
    "diamond",
    "triangle",
    "x",
    "star",
    "dot",
    "dash",
    "plus",
  ]),
  size: integer(2, 72),
  fill: color,
  line: color,
  lineWidth,
});

const cachedNumbers = (value: any) =>
  Array.isArray(value)
    ? value.map((item) => bounded(item, -DOUBLE, DOUBLE) ?? null)
    : undefined;

const errorBars = object(
  {
    type: choice(
      ["fixed", "percentage", "stdDev", "stdErr", "custom"],
      "fixed"
    ),
    value: number(0, DOUBLE),
    include: choice(["both", "plus", "minus"]),
    color: string,
    plus: reference,
    minus: reference,
  },
  ["type"]
);

const series = object(
  {
    name: string,
    nameRef: reference,
    values: reference,
    categories: reference,
    sizes: reference,
    color: string,
    outline: color,
    effects,
    box: object({ quartileMethod: choice(["exclusive", "inclusive"]) }),
    pointColors: (value) =>
      Array.isArray(value)
        ? value.map((item) => (typeof item === "string" ? item : undefined))
        : undefined,
    pointOutlines: (value) =>
      value && typeof value === "object"
        ? Object.fromEntries(
            Object.entries(value).filter(
              ([key, item]) =>
                isIndex(Number(key), MAX_ROW) &&
                (item === null || typeof item === "string")
            )
          )
        : undefined,
    type: choice(["column", "line", "area", "bar"]),
    lineWidth,
    lineDash: choice(DASHES),
    marker,
    trendlines: list(
      object(
        {
          type: choice(
            [
              "linear",
              "exponential",
              "logarithmic",
              "polynomial",
              "power",
              "movingAverage",
            ],
            "linear"
          ),
          order: integer(2, 6),
          period: integer(2, MAX_ROW),
          forward: number(0, DOUBLE),
          backward: number(0, DOUBLE),
          intercept: any,
          name: string,
          color: string,
        },
        ["type"]
      )
    ),
    errorBars,
    xErrorBars: errorBars,
    cache: object({
      name: string,
      values: cachedNumbers,
      sizes: cachedNumbers,
      categories: (value) =>
        Array.isArray(value)
          ? value.map((item) => text(item) ?? "")
          : undefined,
    }),
  },
  ["values"]
);

const GROUPINGS = ["clustered", "stacked", "percentStacked"];

function chartCorner(value: any) {
  if (!isIndex(value?.row, MAX_ROW) || !isIndex(value?.col, MAX_COL))
    return undefined;
  return patched(value, {
    rowOff: drawingPx(value.rowOff),
    colOff: drawingPx(value.colOff),
  });
}

function chartAnchor(value: any) {
  const from = chartCorner(value?.from);
  const to = chartCorner(value?.to);
  return from && to ? patched(value, { from, to }) : undefined;
}

const elementFormat = object({
  fill: color,
  line: color,
  lineWidth,
  text: string,
  textOutline: color,
  effects,
  textEffects: effects,
});

const chartSettings = object(
  {
    ...BOX,
    id: string,
    type: choice(
      [
        "column",
        "bar",
        "line",
        "area",
        "pie",
        "doughnut",
        "scatter",
        "combo",
        "radar",
        "bubble",
        "waterfall",
        "histogram",
        "pareto",
        "boxWhisker",
        "funnel",
        "stock",
      ],
      "column"
    ),
    grouping: choice(GROUPINGS),
    groupings: each(choice(GROUPINGS)),
    title: string,
    categoryAxisTitle: string,
    valueAxisTitle: string,
    secondaryValueAxisTitle: string,
    titleLinks: each((link) =>
      link?.ref && area(link.ref)
        ? patched(link, {
            ref: reference(link.ref),
            text: text(link.text) ?? "",
          })
        : undefined
    ),
    legend: choice(["right", "left", "top", "bottom", "none"]),
    hiddenLegendPoints: counts,
    hiddenCategories: counts,
    waterfallTotals: counts,
    valueAxis,
    secondaryValueAxis: valueAxis,
    categoryAxisScale: object(scale),
    secondaryCategoryAxisScale: object(scale),
    categoryAxisOptions: object(categoryAxis),
    secondaryCategoryAxis: object({
      ...categoryAxis,
      title: string,
      numberFormat: string,
    }),
    categoryAxisFormat: object({ numberFormat: string }),
    dataLabelOptions: object({
      position: choice([
        "auto",
        "center",
        "insideEnd",
        "insideBase",
        "outsideEnd",
        "above",
        "below",
        "left",
        "right",
        "bestFit",
      ]),
      numberFormat: string,
      separator: string,
    }),
    binning: object({
      mode: choice(["auto", "width", "count"]),
      width: positive,
      count: integer(1, 31999),
      overflow: any,
      underflow: any,
    }),
    radarStyle: choice(["marker", "line", "filled"]),
    stockVariant: choice(["hlc", "ohlc"]),
    bubbleScale: integer(0, 300),
    gapWidth: integer(0, 500),
    secondaryGapWidth: integer(0, 500),
    overlap: integer(-100, 100),
    secondaryOverlap: integer(-100, 100),
    style: integer(1, 48),
    anchor: chartAnchor,
    placement: choice(["twoCell", "oneCell", "absolute"]),
    displayBlanksAs: choice(["gap", "zero", "span"]),
    source: reference,
    series: (value) => mapList(Array.isArray(value) ? value : [], series),
    formats: each(elementFormat),
    shapes: list(
      object(
        {
          ...shapeLook,
          x: number(0, 1, 0),
          y: number(0, 1, 0),
          w: number(0, 1, 0),
          h: number(0, 1, 0),
          effects,
        },
        ["prst", "x", "y", "w", "h"]
      )
    ),
  },
  ["type", "series"]
);

export const exportableChart = (chart: any) =>
  chart && typeof chart === "object" ? chartSettings(chart) : null;

/* ---- sparklines -------------------------------------------------- */

const axisType = choice(["individual", "group", "custom"]);

const sparklineSettings = object(
  {
    type: choice(["line", "column", "winloss"], "line"),
    displayEmptyCellsAs: choice(["gap", "zero", "span"]),
    minAxisType: axisType,
    maxAxisType: axisType,
    manualMin: any,
    manualMax: any,
    lineWeight: points,
    dateAxis: string,
    sparklines: (value) =>
      mapList<any>(Array.isArray(value) ? value : [], (item) =>
        item && isCell(item.r, item.c)
          ? patched(item, { f: text(item.f) })
          : null
      ),
  },
  ["type", "sparklines"]
);

export const exportableSparklines = (group: any) =>
  group && typeof group === "object" ? sparklineSettings(group) : null;
