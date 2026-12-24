import React from "react";
import {
  Chart,
  ChartSeries,
  ChartTickLabelPosition,
  ChartToolsLocale,
  ChartType,
  defaultTickLabelPosition,
} from "@lofcz/tinysheet-core";
import { CheckField, NumberField, SelectField } from "./ChartEditorParts";

type Names = ChartToolsLocale["names"];
type Update = (recipe: (chart: Chart) => void) => void;
type Props = {
  tt: ChartToolsLocale;
  chart: Chart;
  disabled: boolean;
  update: Update;
};

/** Types whose axes can be turned round and moved (not the cx: ones). */
const FLEXIBLE: ChartType[] = [
  "column",
  "bar",
  "line",
  "area",
  "combo",
  "scatter",
  "bubble",
  "stock",
];

type AxisField = "valueAxis" | "categoryAxisOptions" | "categoryAxisScale";

/** Applies a change to an axis' options; what is unset leaves no trace. */
function patchAxis<K extends AxisField>(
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

/** Format Axis › minor unit, crossing, position, labels, reverse order. */
export const AxisPlacement: React.FC<
  Props & { axis: "value" | "category" }
> = ({ tt, chart, disabled, update, axis }) => {
  if (!FLEXIBLE.includes(chart.type)) return null;
  const names: Names = tt.names;
  const value = axis === "value";
  const xy = chart.type === "scatter" || chart.type === "bubble";
  const key = value ? "valueAxis" : "categoryAxisOptions";
  const unitKey = value ? "valueAxis" : "categoryAxisScale";
  const options = chart[key];
  const byCategory = !value && !xy;
  // a date axis crosses at a date, which is not entered here
  const byDate = byCategory && !!chart.categoryAxisOptions?.date;
  const usualLabels = defaultTickLabelPosition(chart, axis);
  let crossing: string = options?.crosses ?? "auto";
  if (!options?.crosses && options?.crossesAt != null) crossing = "at";
  const between =
    chart.categoryAxisOptions?.crossBetween ??
    (chart.type === "area" ? "midCat" : "between");
  return (
    <>
      {(value || xy) && (
        <NumberField
          label={names.minorUnit}
          value={chart[unitKey]?.minorUnit}
          min={0}
          disabled={disabled}
          onCommit={(unit) =>
            update((c) =>
              patchAxis(c, unitKey, { minorUnit: unit || undefined })
            )
          }
        />
      )}
      <SelectField
        label={
          value === (chart.type === "bar")
            ? names.verticalAxisCrosses
            : names.horizontalAxisCrosses
        }
        value={crossing}
        disabled={disabled}
        options={[
          { value: "auto", label: names.auto },
          ...(byDate && crossing !== "at"
            ? []
            : [
                {
                  value: "at",
                  label:
                    byCategory && !byDate
                      ? names.atCategoryNumber
                      : names.axisValue,
                },
              ]),
          {
            value: "max",
            label: byCategory
              ? names.atMaximumCategory
              : names.maximumAxisValue,
          },
          // only files set it
          ...(crossing === "min"
            ? [{ value: "min", label: names.minimum }]
            : []),
        ]}
        onChange={(v) =>
          update((c) =>
            patchAxis(c, key, {
              crosses: v === "max" || v === "min" ? v : undefined,
              crossesAt: v === "at" ? Number(byCategory) : undefined,
            })
          )
        }
      />
      {crossing === "at" && (
        <NumberField
          label={
            byCategory && !byDate ? names.atCategoryNumber : names.axisValue
          }
          value={options?.crossesAt}
          min={byCategory ? 1 : undefined}
          disabled={disabled}
          onCommit={(crossesAt) =>
            update((c) => patchAxis(c, key, { crossesAt }))
          }
        />
      )}
      {byCategory && (
        <SelectField
          label={names.axisPosition}
          value={between}
          disabled={disabled}
          options={[
            { value: "midCat", label: names.onTickMarks },
            { value: "between", label: names.betweenTickMarks },
          ]}
          onChange={(v) =>
            update((c) => {
              const usual = c.type === "area" ? "midCat" : "between";
              patchAxis(c, "categoryAxisOptions", {
                crossBetween:
                  v === usual ? undefined : (v as "midCat" | "between"),
              });
            })
          }
        />
      )}
      <SelectField
        label={names.labelPosition}
        value={options?.labelPosition ?? usualLabels}
        disabled={disabled}
        options={[
          { value: "nextTo", label: names.nextToAxis },
          { value: "high", label: names.labelsHigh },
          { value: "low", label: names.labelsLow },
          { value: "none", label: names.noLabels },
        ]}
        onChange={(v) =>
          update((c) =>
            patchAxis(c, key, {
              labelPosition:
                v === usualLabels ? undefined : (v as ChartTickLabelPosition),
            })
          )
        }
      />
      <CheckField
        label={byCategory ? names.categoriesReversed : names.valuesReversed}
        checked={!!options?.reversed}
        disabled={disabled}
        onChange={(on) =>
          update((c) => patchAxis(c, key, { reversed: on || undefined }))
        }
      />
    </>
  );
};

/** Format Data Series › Series Options: overlap, gap width, smoothed line. */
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
  const gapOnly = ["waterfall", "histogram", "pareto", "funnel"].includes(type);
  const gap = series.secondary ? "secondaryGapWidth" : "gapWidth";
  const overlap = series.secondary ? "secondaryOverlap" : "overlap";
  const lines = kind === "line" || (kind === "scatter" && chart.scatterLines);
  const at = chart.series.indexOf(series);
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
      {lines && (
        <CheckField
          label={tt.names.smoothedLine}
          checked={!!series.smooth}
          disabled={disabled}
          onChange={(on) =>
            update((c) => {
              const s = c.series[at];
              if (!s) return;
              if (on) s.smooth = true;
              else delete s.smooth;
            })
          }
        />
      )}
    </>
  );
};
