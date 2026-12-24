/**
 * The date axis (c:dateAx): the categories stand at their distance in time,
 * counted in base units (days, months or years) from the first date.
 */
import { formatWithCode } from "./svg";
import type {
  ChartDateAxisOptions,
  ChartRenderModel,
  ChartTimeUnit,
} from "./types";

const DAY = 86400000;
const EPOCH = Date.UTC(1899, 11, 30);
const MAX_TICKS = 1000;

const dateOf = (serial: number) => new Date(EPOCH + Math.floor(serial) * DAY);

const RANK: Record<ChartTimeUnit, number> = { days: 0, months: 1, years: 2 };

/** The number of the base unit a date is in. */
function unitOf(serial: number, base: ChartTimeUnit) {
  if (base === "days") return Math.floor(serial);
  const d = dateOf(serial);
  return base === "years"
    ? d.getUTCFullYear()
    : d.getUTCFullYear() * 12 + d.getUTCMonth();
}

/** The first day of a base unit. */
function startOf(unit: number, base: ChartTimeUnit) {
  if (base === "days") return unit;
  const time =
    base === "years"
      ? Date.UTC(unit, 0, 1)
      : Date.UTC(Math.floor(unit / 12), unit % 12, 1);
  return Math.round((time - EPOCH) / DAY);
}

/** `serial` moved by `by` units; 31 January and a month is 28 February. */
function moved(serial: number, by: number, unit: ChartTimeUnit) {
  if (unit === "days") return serial + by;
  const d = dateOf(serial);
  const month = d.getUTCMonth() + by * (unit === "years" ? 12 : 1);
  const last = new Date(Date.UTC(d.getUTCFullYear(), month + 1, 0));
  last.setUTCDate(Math.min(d.getUTCDate(), last.getUTCDate()));
  return Math.round((last.getTime() - EPOCH) / DAY);
}

/** The unit of the smallest distance between two dates. */
function baseUnitOf(dates: number[]): ChartTimeUnit {
  const sorted = Array.from(new Set(dates.map(Math.floor))).sort(
    (a, b) => a - b
  );
  let least = Infinity;
  for (let i = 1; i < sorted.length; i += 1)
    least = Math.min(least, sorted[i] - sorted[i - 1]);
  if (!Number.isFinite(least) || least < 28) return "days";
  return least < 365 ? "months" : "years";
}

const STEPS: [number, ChartTimeUnit][] = [
  ...[1, 2, 7, 14].map((n) => [n, "days"] as [number, ChartTimeUnit]),
  ...[1, 2, 3, 6].map((n) => [n, "months"] as [number, ChartTimeUnit]),
  ...[1, 2, 5, 10, 20, 50, 100, 200, 500, 1000].map(
    (n) => [n, "years"] as [number, ChartTimeUnit]
  ),
];
const DAYS: Record<ChartTimeUnit, number> = { days: 1, months: 28, years: 365 };

export type DateScale = {
  /** Base units on the axis. */
  slots: number;
  /** The base unit of each category, from 0. */
  positions: number[];
  slotOf: (serial: number) => number;
  /** Major ticks, by default at most `most`. */
  ticks: (most: number) => { at: number; serial: number }[];
  minorTicks: (most: number) => number[];
};

export function makeDateScale(
  dates: number[],
  options: ChartDateAxisOptions
): DateScale {
  const base = options.baseUnit ?? baseUnitOf(dates);
  const units = dates.map((d) => unitOf(d, base));
  const from = options.min != null ? unitOf(options.min, base) : null;
  const to = options.max != null ? unitOf(options.max, base) : null;
  const first = from ?? units.reduce((a, b) => Math.min(a, b), Infinity);
  const last = Math.max(
    first,
    to ?? units.reduce((a, b) => Math.max(a, b), -Infinity)
  );
  const slots = last - first + 1;
  const start = startOf(first, base);
  const end = startOf(last, base);
  const slotOf = (serial: number) => unitOf(serial, base) - first;
  const walk = (by: number, unit: ChartTimeUnit) => {
    const about = (end - start) / (DAYS[unit] * by);
    const step = by * Math.max(1, Math.ceil(about / MAX_TICKS));
    const out: { at: number; serial: number }[] = [];
    for (let i = 0; i <= MAX_TICKS; i += 1) {
      const serial = moved(start, i * step, unit);
      if (serial > end) break;
      const at = slotOf(serial);
      if (!out.length || at > out[out.length - 1].at) out.push({ at, serial });
    }
    return out;
  };
  const whole = (v: number | undefined) =>
    v != null && Number.isFinite(v) && v > 0 ? Math.max(1, Math.round(v)) : 0;
  return {
    slots,
    positions: units.map((u) => u - first),
    slotOf,
    ticks: (most) => {
      const own = whole(options.majorUnit);
      if (own) return walk(own, options.majorTimeUnit ?? base);
      const [by, unit] = STEPS.find(
        ([n, u]) =>
          RANK[u] >= RANK[base] &&
          (end - start) / (DAYS[u] * n) < Math.max(1, most)
      ) ?? [1000, "years"];
      return walk(by, unit);
    },
    minorTicks: (most) => {
      const own = whole(options.minorUnit);
      if (own) return walk(own, options.minorTimeUnit ?? base).map((t) => t.at);
      return slots <= most ? walk(1, base).map((t) => t.at) : [];
    },
  };
}

/** Whether a date is within the bounds set for the axis. */
export function dateInBounds(
  serial: number,
  { min, max }: ChartDateAxisOptions
) {
  return (min == null || serial >= min) && (max == null || serial < max + 1);
}

/** The date scale of a model whose points are in order of date. */
export function dateAxisOf(model: ChartRenderModel) {
  const dates = model.categoryDates;
  if (!dates) return {};
  return {
    dates: makeDateScale(
      dates.values as number[],
      model.categoryAxisOptions?.date ?? {}
    ),
    dateFormat: (serial: number) => formatWithCode(dates.format, serial),
  };
}
