import React, { useContext } from "react";
import {
  Chart,
  ChartBoxOptions,
  chartAxisFor,
  isOffice2016Chart,
  chartSecondaryXHasValues,
  resolveChartModel,
  chartCategoriesAreDates,
  chartCategoryDates,
  ChartDateAxisOptions,
  ChartLineDash,
  ChartMarker,
  ChartMarkerSymbol,
  chartSeriesIsLine,
  ChartSecondaryCategoryAxis,
  ChartSeries,
  ChartTickLabelPosition,
  ChartTimeUnit,
  ChartToolsLocale,
  ChartType,
  ChartValueAxisOptions,
  defaultTickLabelPosition,
  locale,
} from "@lofcz/tinysheet-core";
import WorkbookContext from "../../context";
import {
  CheckField,
  DateField,
  NumberField,
  SelectField,
} from "./ChartEditorParts";
import { ColorField } from "./ColorField";

type Update = (recipe: (chart: Chart) => void) => void;
type Props = {
  tt: ChartToolsLocale;
  chart: Chart;
  disabled: boolean;
  update: Update;
};

export type ChartAxisElement =
  | "categoryAxis"
  | "valueAxis"
  | "secondaryCategoryAxis"
  | "secondaryValueAxis";

export const isAxisElement = (element: string): element is ChartAxisElement =>
  /^(categoryAxis|valueAxis|secondaryCategoryAxis|secondaryValueAxis)$/.test(
    element
  );

const FIELDS = {
  categoryAxis: "categoryAxisOptions",
  valueAxis: "valueAxis",
  secondaryCategoryAxis: "secondaryCategoryAxis",
  secondaryValueAxis: "secondaryValueAxis",
} as const;

type AxisField =
  | (typeof FIELDS)[ChartAxisElement]
  | "categoryAxisScale"
  | "secondaryCategoryAxisScale";

/** Whether an axis across is one of values (scatter and bubble charts). */
const hasXValues = (chart: Chart, element: ChartAxisElement) =>
  chart.type === "scatter" ||
  chart.type === "bubble" ||
  (element === "secondaryCategoryAxis" && chartSecondaryXHasValues(chart));

/** Applies a change to an axis' options; what is unset leaves no trace. */
export function patchAxis<K extends AxisField>(
  chart: Chart,
  key: K,
  patch: Partial<NonNullable<Chart[K]>>
) {
  const next = Object.fromEntries(
    Object.entries({ ...chart[key], ...patch }).filter(
      ([, v]) => v !== undefined
    )
  );
  if (Object.keys(next).length) chart[key] = next as Chart[K];
  else delete chart[key];
}

/** Whether an axis is shown. */
function axisShown(chart: Chart, element: ChartAxisElement) {
  if (element === "secondaryCategoryAxis")
    return !!chart.secondaryCategoryAxis?.visible;
  return chart.axes?.[SHOWN[element]] !== false;
}

const SHOWN = {
  categoryAxis: "category",
  valueAxis: "value",
  secondaryValueAxis: "secondaryValue",
} as const;

function showAxis(chart: Chart, element: ChartAxisElement, on: boolean) {
  if (element === "secondaryCategoryAxis") {
    patchAxis(chart, "secondaryCategoryAxis", { visible: on || undefined });
    return;
  }
  const next = { ...chart.axes };
  if (on) delete next[SHOWN[element]];
  else next[SHOWN[element]] = false;
  if (Object.keys(next).length) chart.axes = next;
  else delete chart.axes;
}

/** Bounds, units and logarithmic scale of an axis of values. */
const ValueScale: React.FC<
  Props & {
    field:
      | "valueAxis"
      | "secondaryValueAxis"
      | "categoryAxisScale"
      | "secondaryCategoryAxisScale";
  }
> = ({ tt: { names }, chart, disabled, update, field }) => {
  const scale: ChartValueAxisOptions = chart[field] ?? {};
  const number = (
    label: string,
    key: "min" | "max" | "majorUnit" | "minorUnit"
  ) => {
    const unit = key.length > 3;
    return (
      <NumberField
        label={label}
        value={scale[key]}
        min={unit ? 0 : undefined}
        disabled={disabled}
        onCommit={(v) =>
          update((c) =>
            patchAxis(c, field, { [key]: unit ? v || undefined : v })
          )
        }
      />
    );
  };
  return (
    <>
      <div className="fortune-chart-editor-sub">
        <span className="fortune-chart-editor-label">{names.bounds}</span>
        <div className="fortune-chart-editor-row">
          {number(names.minimum, "min")}
          {number(names.maximum, "max")}
        </div>
        {number(names.majorUnit, "majorUnit")}
        {scale.logBase == null && number(names.minorUnit, "minorUnit")}
      </div>
      {!isOffice2016Chart(chart.type) && (
        <CheckField
          label={names.logarithmicScale}
          checked={scale.logBase != null}
          disabled={disabled}
          onChange={(on) =>
            update((c) => patchAxis(c, field, { logBase: on ? 10 : undefined }))
          }
        />
      )}
      {scale.logBase != null && (
        <NumberField
          label={names.logarithmBase}
          value={scale.logBase}
          min={2}
          max={1000}
          disabled={disabled}
          onCommit={(logBase) =>
            update((c) => patchAxis(c, field, { logBase: logBase ?? 10 }))
          }
        />
      )}
    </>
  );
};

/** Axis Type and, for a date axis, its bounds and units. */
const DateScale: React.FC<
  Props & { field: "categoryAxisOptions" | "secondaryCategoryAxis" }
> = ({ tt: { names }, chart, disabled, update, field }) => {
  const { context } = useContext(WorkbookContext);
  const { date, text } = chart[field] ?? {};
  const secondary = field === "secondaryCategoryAxis";
  const patchDate = (patch: Partial<ChartDateAxisOptions>) =>
    update((c) => {
      const next = Object.fromEntries(
        Object.entries({ ...c[field]?.date, ...patch }).filter(
          ([, v]) => v !== undefined
        )
      );
      patchAxis(c, field, { date: next });
    });
  let type = "auto";
  if (text) type = "text";
  else if (date?.auto === false) type = "date";
  const units = (["days", "months", "years"] as ChartTimeUnit[]).map((u) => ({
    value: u,
    label: names[u as "days" | "months" | "years"],
  }));
  const unit = (key: "major" | "minor") => {
    const label = names[`${key}Unit`];
    const size = date?.[`${key}Unit`];
    return (
      <div className="fortune-chart-editor-row">
        <NumberField
          label={label}
          value={size}
          min={1}
          disabled={disabled}
          onCommit={(v) =>
            patchDate({
              [`${key}Unit`]: v == null ? undefined : Math.round(v),
              ...(v == null ? { [`${key}TimeUnit`]: undefined } : {}),
            })
          }
        />
        <SelectField
          label={names.timeUnit.replace("{unit}", label)}
          value={date?.[`${key}TimeUnit`] ?? date?.baseUnit ?? "days"}
          disabled={disabled || size == null}
          options={units}
          onChange={(v) =>
            patchDate({ [`${key}TimeUnit`]: v as ChartTimeUnit })
          }
        />
      </div>
    );
  };
  return (
    <>
      <SelectField
        label={names.axisType}
        value={type}
        disabled={disabled}
        options={[
          { value: "auto", label: names.automaticAxisType },
          { value: "text", label: names.textAxis },
          { value: "date", label: names.dateAxis },
        ]}
        onChange={(v) =>
          update((c) => {
            const { auto, ...rest } = c[field]?.date ?? {};
            const dated =
              v === "auto" && chartCategoriesAreDates(context, c, secondary);
            let next: ChartDateAxisOptions | undefined;
            if (v === "date") next = { ...rest, auto: false };
            else if (dated) next = rest;
            patchAxis(c, field, {
              text: v === "text" || undefined,
              date: next,
              // the number of a category is not a date
              ...(!next !== !c[field]?.date ? { crossesAt: undefined } : {}),
            });
          })
        }
      />
      {date && (
        <div className="fortune-chart-editor-sub">
          <span className="fortune-chart-editor-label">{names.bounds}</span>
          <div className="fortune-chart-editor-row">
            <DateField
              label={names.minimum}
              value={date.min}
              disabled={disabled}
              onCommit={(min) => patchDate({ min })}
            />
            <DateField
              label={names.maximum}
              value={date.max}
              disabled={disabled}
              onCommit={(max) => patchDate({ max })}
            />
          </div>
          <span className="fortune-chart-editor-label">{names.units}</span>
          {unit("major")}
          {unit("minor")}
          <SelectField
            label={names.baseUnit}
            value={date.baseUnit ?? ""}
            disabled={disabled}
            options={[{ value: "", label: names.auto }, ...units]}
            onChange={(v) =>
              patchDate({ baseUnit: (v || undefined) as ChartTimeUnit })
            }
          />
        </div>
      )}
      {!date && (
        <NumberField
          label={names.intervalBetweenLabels}
          value={chart[field]?.labelInterval}
          min={1}
          disabled={disabled}
          onCommit={(v) =>
            update((c) =>
              patchAxis(c, field, {
                labelInterval: v == null ? undefined : Math.round(v),
              })
            )
          }
        />
      )}
    </>
  );
};

/** Where the axis across crosses this one, and the order of its values. */
const Crossing: React.FC<Props & { element: ChartAxisElement }> = ({
  tt: { names },
  chart,
  disabled,
  update,
  element,
}) => {
  const key = FIELDS[element];
  const options: ChartSecondaryCategoryAxis | ChartValueAxisOptions =
    chart[key] ?? {};
  const value = element === "valueAxis" || element === "secondaryValueAxis";
  const xy = hasXValues(chart, element);
  const byCategory = !value && !xy;
  const primary = chart.categoryAxisOptions;
  const second = element === "secondaryCategoryAxis";
  const date = byCategory
    ? (options as ChartSecondaryCategoryAxis).date
    : undefined;
  // without a choice the secondary value axis is across from the primary one
  let usual: "min" | "max" | undefined;
  if (second) usual = primary?.crosses === "max" ? "min" : "max";
  let crossing: string = options.crosses ?? usual ?? "auto";
  if (!options.crosses && options.crossesAt != null) crossing = "at";
  if (second && crossing === "min") crossing = "auto";
  const reversed = options.reversed ?? (second && !!primary?.reversed);
  const usualBetween =
    (second && primary?.crossBetween) ||
    (chart.type === "area" ? "midCat" : "between");
  let atLabel: string = names.axisValue;
  let maxLabel: string = names.maximumAxisValue;
  let reverseLabel: string = names.valuesReversed;
  if (date) {
    atLabel = names.atDate;
    maxLabel = names.atMaximumDate;
    reverseLabel = names.datesReversed;
  } else if (byCategory) {
    atLabel = names.atCategoryNumber;
    maxLabel = names.atMaximumCategory;
    reverseLabel = names.categoriesReversed;
  }
  const { context } = useContext(WorkbookContext);
  const firstDate = () =>
    date?.min ??
    chartCategoryDates(context, chart, second).reduce(
      (a, b) => Math.min(a, b),
      Infinity
    );
  return (
    <>
      <SelectField
        label={
          value ===
          (chartAxisFor(chart, "horizontal", element.startsWith("second")) ===
            "value")
            ? names.verticalAxisCrosses
            : names.horizontalAxisCrosses
        }
        value={crossing}
        disabled={disabled}
        options={[
          { value: "auto", label: names.auto },
          { value: "at", label: atLabel },
          { value: "max", label: maxLabel },
          // only files set it
          ...(crossing === "min"
            ? [{ value: "min", label: names.minimum }]
            : []),
        ]}
        onChange={(v) =>
          update((c) => {
            let crosses: "min" | "max" | undefined;
            if (v === "max" || v === "min") crosses = v;
            else if (v === "auto" && second) crosses = "min";
            if (crosses === usual) crosses = undefined;
            let at: number | undefined;
            if (v === "at") {
              at = Number(byCategory);
              if (date) at = firstDate();
              if (!Number.isFinite(at)) at = 1;
            }
            patchAxis(c, key, { crosses, crossesAt: at });
          })
        }
      />
      {crossing === "at" &&
        (date ? (
          <DateField
            label={atLabel}
            value={options.crossesAt}
            disabled={disabled}
            onCommit={(crossesAt) =>
              update((c) => patchAxis(c, key, { crossesAt }))
            }
          />
        ) : (
          <NumberField
            label={atLabel}
            value={options.crossesAt}
            min={byCategory ? 1 : undefined}
            disabled={disabled}
            onCommit={(at) =>
              update((c) =>
                patchAxis(c, key, {
                  crossesAt: byCategory && at != null ? Math.round(at) : at,
                })
              )
            }
          />
        ))}
      {byCategory && (
        <SelectField
          label={names.axisPosition}
          value={
            (options as ChartSecondaryCategoryAxis).crossBetween ?? usualBetween
          }
          disabled={disabled}
          options={[
            { value: "midCat", label: names.onTickMarks },
            { value: "between", label: names.betweenTickMarks },
          ]}
          onChange={(v) =>
            update((c) =>
              patchAxis(
                c,
                key as "categoryAxisOptions" | "secondaryCategoryAxis",
                {
                  crossBetween:
                    v === usualBetween
                      ? undefined
                      : (v as "midCat" | "between"),
                }
              )
            )
          }
        />
      )}
      <CheckField
        label={reverseLabel}
        checked={reversed}
        disabled={disabled}
        onChange={(on) =>
          update((c) =>
            patchAxis(c, key, {
              reversed: on === (second && !!primary?.reversed) ? undefined : on,
            })
          )
        }
      />
    </>
  );
};

/** Format Axis › Axis Options and Labels, for each axis what Excel offers. */
export const AxisOptions: React.FC<Props & { element: ChartAxisElement }> = (
  props
) => {
  const { tt, chart, disabled, update, element } = props;
  const { names } = tt;
  const key = FIELDS[element];
  const value = element === "valueAxis" || element === "secondaryValueAxis";
  const upright = isOffice2016Chart(chart.type);
  const xy = hasXValues(chart, element);
  const usualLabels = element.startsWith("secondary")
    ? "nextTo"
    : defaultTickLabelPosition(chart, value ? "value" : "category");
  const labels = chart[key]?.labelPosition;
  let position: ChartTickLabelPosition = labels ?? usualLabels;
  if (upright && position !== "none") position = "nextTo";
  return (
    <>
      <CheckField
        label={names.showAxis}
        checked={axisShown(chart, element)}
        disabled={disabled}
        onChange={(on) => update((c) => showAxis(c, element, on))}
      />
      {(value || xy) && (
        <ValueScale
          {...props}
          field={
            value
              ? (key as "valueAxis")
              : element === "secondaryCategoryAxis"
                ? "secondaryCategoryAxisScale"
                : "categoryAxisScale"
          }
        />
      )}
      {!value && !xy && !upright && (
        <DateScale {...props} field={key as "categoryAxisOptions"} />
      )}
      {!upright && <Crossing {...props} />}
      <SelectField
        label={names.labelPosition}
        value={position}
        disabled={disabled}
        options={[
          { value: "nextTo", label: names.nextToAxis },
          ...(upright
            ? []
            : [
                { value: "high", label: names.labelsHigh },
                { value: "low", label: names.labelsLow },
              ]),
          { value: "none", label: names.noLabels },
        ]}
        onChange={(v) =>
          update((c) =>
            patchAxis(c, key, {
              labelPosition:
                v === usualLabels || (upright && v !== "none")
                  ? undefined
                  : (v as ChartTickLabelPosition),
            })
          )
        }
      />
    </>
  );
};

const MARKER_SYMBOLS: ChartMarkerSymbol[] = [
  "circle",
  "square",
  "diamond",
  "triangle",
  "x",
  "star",
  "dot",
  "dash",
  "plus",
];

/** Changes the markers of a series; what is unset leaves no trace. */
function patchMarker(s: ChartSeries, patch: Partial<ChartMarker>) {
  const next = Object.fromEntries(
    Object.entries({ ...s.marker, ...patch }).filter(([, v]) => v !== undefined)
  );
  if (Object.keys(next).length) s.marker = next;
  else delete s.marker;
}

/** Box and whisker: the points, the means and how quartiles are found. */
const BoxOptions: React.FC<{
  names: ChartToolsLocale["names"];
  box: ChartBoxOptions;
  disabled?: boolean;
  onChange: (patch: ChartBoxOptions) => void;
}> = ({ names, box, disabled, onChange }) => (
  <>
    {(
      [
        ["innerPoints", names.innerPoints, false],
        ["outliers", names.outlierPoints, true],
        ["meanMarker", names.meanMarkers, true],
        ["meanLine", names.meanLine, false],
      ] as const
    ).map(([key, label, usual]) => (
      <CheckField
        key={key}
        label={label}
        checked={box[key] ?? usual}
        disabled={disabled}
        onChange={(on) => onChange({ [key]: on })}
      />
    ))}
    <SelectField
      label={names.quartiles}
      value={box.quartileMethod ?? "exclusive"}
      disabled={disabled}
      options={[
        { value: "exclusive", label: names.quartilesExclusive },
        { value: "inclusive", label: names.quartilesInclusive },
      ]}
      onChange={(quartileMethod) =>
        onChange({
          quartileMethod: quartileMethod as ChartBoxOptions["quartileMethod"],
        })
      }
    />
  </>
);

/** Format Data Series › Series Options: overlap, gap width, line, markers. */
export const SeriesShape: React.FC<Props & { series: ChartSeries }> = ({
  tt,
  chart,
  disabled,
  update,
  series,
}) => {
  const { type } = chart;
  const kind = type === "combo" ? (series.type ?? "column") : type;
  const bars = kind === "column" || kind === "bar";
  const gapOnly = isOffice2016Chart(type);
  const gap = series.secondary ? "secondaryGapWidth" : "gapWidth";
  const overlap = series.secondary ? "secondaryOverlap" : "overlap";
  const { context } = useContext(WorkbookContext);
  const { shape } = locale(context);
  const lines = chartSeriesIsLine(chart, series) && series.lines !== false;
  const marked =
    kind === "line" ||
    kind === "scatter" ||
    (kind === "radar" && (chart.radarStyle ?? "marker") === "marker");
  const marker = series.marker ?? {};
  const hasMarkers =
    series.markers ??
    (kind === "radar" ||
      chart.markers !== false ||
      (kind === "scatter" && !lines));
  const at = chart.series.indexOf(series);
  // what is automatic has the colour of the series
  const markerColor =
    marked && hasMarkers
      ? resolveChartModel(context, chart).series[at]?.color
      : undefined;
  const set = (recipe: (s: ChartSeries) => void) =>
    update((c) => {
      if (c.series[at]) recipe(c.series[at]);
    });
  const field = (
    name: typeof gap | typeof overlap,
    label: string,
    min: number,
    max: number
  ) => (
    <NumberField
      label={`${label} (%)`}
      value={chart[name]}
      min={min}
      max={max}
      disabled={disabled}
      onCommit={(v) =>
        update((c) => {
          if (v == null) delete c[name];
          else c[name] = Math.round(v);
        })
      }
    />
  );
  return (
    <>
      {bars && field(overlap, tt.names.seriesOverlap, -100, 100)}
      {(bars || gapOnly) && field(gap, tt.names.gapWidth, 0, 500)}
      {type === "boxWhisker" && (
        <BoxOptions
          names={tt.names}
          box={series.box ?? {}}
          disabled={disabled}
          onChange={(patch) =>
            set((s) => {
              s.box = { ...s.box, ...patch };
            })
          }
        />
      )}
      {marked && (
        <SelectField
          label={tt.names.markerType}
          value={hasMarkers ? (marker.symbol ?? "circle") : "none"}
          disabled={disabled}
          options={[
            { value: "none", label: locale(context).chart.none },
            ...MARKER_SYMBOLS.map((value) => ({
              value,
              label: tt.markers[value],
            })),
          ]}
          onChange={(v) =>
            set((s) => {
              s.markers = v !== "none";
              if (v !== "none")
                patchMarker(s, {
                  symbol: v === "circle" ? undefined : (v as ChartMarkerSymbol),
                });
            })
          }
        />
      )}
      {marked && hasMarkers && (
        <>
          <NumberField
            label={`${tt.names.markerSize} (pt)`}
            value={marker.size ?? 5}
            min={2}
            max={72}
            step={1}
            disabled={disabled}
            onCommit={(v) =>
              set((s) =>
                patchMarker(s, {
                  size: v == null || v === 5 ? undefined : Math.round(v),
                })
              )
            }
          />
          {!["x", "star", "plus"].includes(marker.symbol ?? "") && (
            <ColorField
              label={tt.names.markerFill}
              value={marker.fill ?? markerColor}
              none={marker.fill === null}
              noneLabel={tt.format.noFill}
              autoLabel={tt.format.automatic}
              disabled={disabled}
              onChange={(fill) => set((s) => patchMarker(s, { fill }))}
            />
          )}
          <ColorField
            label={tt.names.markerLine}
            value={marker.line ?? markerColor}
            none={marker.line === null}
            noneLabel={tt.format.noOutline}
            autoLabel={tt.format.automatic}
            disabled={disabled}
            onChange={(line) => set((s) => patchMarker(s, { line }))}
          />
        </>
      )}
      {lines && (
        <>
          <NumberField
            label={`${tt.names.lineWidth} (pt)`}
            value={series.lineWidth ?? 2.25}
            min={0.25}
            max={1584}
            step={0.25}
            disabled={disabled}
            onCommit={(v) =>
              set((s) => {
                if (v == null || v === 2.25) delete s.lineWidth;
                else s.lineWidth = v;
              })
            }
          />
          <SelectField
            label={shape.dash}
            value={series.lineDash ?? "solid"}
            disabled={disabled}
            options={[
              { value: "solid", label: shape.dashSolid },
              { value: "sysDot", label: shape.dashDot },
              { value: "sysDash", label: tt.format.dashSquareDot },
              { value: "dash", label: shape.dashDash },
              { value: "dashDot", label: shape.dashDashDot },
              { value: "lgDash", label: shape.dashLong },
              // only files set it
              ...(series.lineDash === "dot"
                ? [{ value: "dot", label: tt.format.dashPlainDot }]
                : []),
            ]}
            onChange={(v) =>
              set((s) => {
                if (v === "solid") delete s.lineDash;
                else s.lineDash = v as ChartLineDash;
              })
            }
          />
        </>
      )}
      {lines && kind !== "radar" && (
        <CheckField
          label={tt.names.smoothedLine}
          checked={!!series.smooth}
          disabled={disabled}
          onChange={(on) =>
            set((s) => {
              if (on) s.smooth = true;
              else delete s.smooth;
            })
          }
        />
      )}
    </>
  );
};
