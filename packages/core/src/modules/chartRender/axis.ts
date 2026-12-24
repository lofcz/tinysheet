/** Excel-like value-axis scale (nice 1–2–5 steps and padded extents). */

export type AxisScale = {
  min: number;
  max: number;
  step: number;
  ticks: number[];
  /** Logarithmic scales: the base (`step` is the first tick then). */
  logBase?: number;
  /** Distance of the minor gridlines, else half a step. */
  minorUnit?: number;
  /** Values in reverse order, the highest at the left or bottom end. */
  reversed?: boolean;
};

/** Explicit value-axis bounds / major unit from chart XML (c:scaling / c:majorUnit). */
export type AxisScaleOverrides = {
  min?: number;
  max?: number;
  majorUnit?: number;
  logBase?: number;
};

const CLUSTER_RATIO = 1 / 6;
const PAD = 0.05;
/** Ticks of an axis; a major unit that asks for more is multiplied. */
const MAX_TICKS = 1000;

function getFirstDegree(val: number): { val: number; numPow: number } {
  if (!Number.isFinite(val) || val === 0) {
    return { val: 1, numPow: 1 };
  }

  const [mantissa, exponent] = Math.abs(val).toExponential().split("e");
  return { val: Number(mantissa), numPow: Number(`1e${exponent}`) };
}

/** Snap mantissa into Excel-like 1–2–5 buckets. */
function getStepMantissa(step: number): number {
  if (step > 1 && step <= 2) return 2;
  if (step > 2 && step <= 5) return 5;
  if (step > 5 && step <= 10) return 10;
  if (step > 10 && step <= 20) return 20;
  return step;
}

/**
 * Padded data range before nice-step snapping.
 * All-positive: usually min=0 and max = dataMax * 1.05 unless values are
 * tightly clustered near the top ((max-min)/max < 1/6).
 */
export function getTrueMinMax(
  dataMin: number,
  dataMax: number
): { min: number; max: number } {
  const yMin = dataMin;
  const yMax = dataMax;
  if (!Number.isFinite(yMin) || !Number.isFinite(yMax)) {
    return { min: 0, max: 1 };
  }
  if (yMin === yMax) {
    if (yMin === 0) return { min: 0, max: 1 };
    if (yMin > 0) return { min: 0, max: yMax + PAD * yMax };
    return { min: yMin + PAD * yMin, max: 0 };
  }

  let axisMin: number;
  let axisMax: number;

  if (yMin >= 0 && yMax >= 0) {
    const diffMaxMin = (yMax - yMin) / yMax;
    if (CLUSTER_RATIO > diffMaxMin) {
      axisMin = yMin - (yMax - yMin) / 2;
      axisMax = yMax + PAD * (yMax - yMin);
    } else {
      axisMin = 0;
      axisMax = yMax + PAD * (yMax - 0);
    }
  } else if (yMin <= 0 && yMax <= 0) {
    const diffMaxMin = (yMin - yMax) / yMin;
    axisMin = yMin + PAD * (yMin - yMax);
    if (CLUSTER_RATIO < diffMaxMin) {
      axisMax = 0;
    } else {
      axisMax = yMax - (yMin - yMax) / 2;
    }
  } else {
    axisMax = yMax + PAD * (yMax - yMin);
    axisMin = yMin + PAD * (yMin - yMax);
  }

  if (axisMin === axisMax) {
    if (axisMin < 0) axisMax = 0;
    else axisMin = 0;
  }

  return { min: axisMin, max: axisMax };
}

export function computeAxisStep(axisMin: number, axisMax: number): number {
  const span = Math.abs(axisMax - axisMin);
  if (!(span > 0) || !Number.isFinite(span)) {
    return 1;
  }
  const first = getFirstDegree(span / 10);
  return getStepMantissa(first.val) * first.numPow;
}

function finiteOverride(value: number | undefined): number | undefined {
  return value != null && Number.isFinite(value) ? value : undefined;
}

function decimalsForStep(step: number): number {
  if (!(step > 0) || step >= 1) return 0;
  const [mantissa, exponent] = Number(step.toPrecision(10))
    .toExponential()
    .split("e");
  const digits = mantissa.length > 1 ? mantissa.length - 2 : 0;
  return Math.max(0, digits - Number(exponent));
}

function roundAxisValue(value: number, step: number): number {
  if (!Number.isFinite(value)) return 0;
  if (Math.abs(value) < step * 1e-9) return 0;
  const decimals = decimalsForStep(step) + 2;
  // toFixed knows a hundred decimals
  return Number(
    decimals <= 100 ? value.toFixed(decimals) : value.toPrecision(12)
  );
}

export function buildAxisTicks(
  axisMin: number,
  axisMax: number,
  step: number,
  overrides?: Pick<AxisScaleOverrides, "min" | "max">
): number[] {
  if (!(step > 0) || !Number.isFinite(step)) {
    return [0, 1];
  }

  const manualMin = finiteOverride(overrides?.min);
  const manualMax = finiteOverride(overrides?.max);

  let minUnit: number;
  if (manualMin != null) {
    minUnit = manualMin;
  } else if (manualMax != null && manualMax > axisMin && manualMax >= 0) {
    const stepCount = Math.ceil((manualMax - axisMin) / step);
    minUnit = manualMax - stepCount * step;
  } else {
    minUnit = Math.floor(axisMin / step) * step;
  }

  const ticks: number[] = [];
  for (let i = 0; i < MAX_TICKS; i += 1) {
    const cleaned = roundAxisValue(minUnit + step * i, step);
    ticks.push(cleaned);

    if (axisMax === 0 && cleaned === 0 && i > 0) {
      break;
    }

    // Explicit max: stop on >=. Auto max: include the first tick past the padded bound.
    if (manualMax != null) {
      if (cleaned >= axisMax) break;
    } else if (cleaned > axisMax) {
      break;
    }
  }

  if (ticks.length === 0) {
    return [0, 1];
  }
  return ticks;
}

/**
 * General-like tick label: show only the decimals needed for the step grid
 * (0.5 → one decimal; 1 → integers), strip trailing zeros.
 */
export function formatAxisTick(value: number, step: number): string {
  if (!Number.isFinite(value)) return "";
  if (Math.abs(value) < step * 1e-9) return "0";

  const decimals = decimalsForStep(step);
  if (decimals > 10 || Math.abs(value) >= 1e21) {
    // Excel's General: 5E-14, 1.5E+22
    const [mantissa, exponent] = Number(value.toPrecision(10))
      .toExponential()
      .split("e");
    return `${mantissa}E${exponent[0]}${exponent.slice(1).padStart(2, "0")}`;
  }
  if (decimals === 0) {
    return String(Math.round(value));
  }
  const factor = 10 ** decimals;
  const rounded = Math.round(value * factor) / factor;
  return rounded
    .toFixed(decimals)
    .replace(/(\.\d*?[1-9])0+$/, "$1")
    .replace(/\.0+$/, "");
}

/** Where a value lies along the axis from its left or bottom end, 0–1. */
export function axisFraction(scale: AxisScale, value: number): number {
  const { min, max } = scale;
  const v = Math.min(max, Math.max(min, value));
  const at = scale.logBase
    ? Math.log(v / min) / (Math.log(max / min) || 1)
    : (v - min) / (max - min || 1);
  return scale.reversed ? 1 - at : at;
}

/** The values of the minor gridlines after tick `i`. */
export function minorTicks(scale: AxisScale, i: number): number[] {
  const { ticks, max, logBase } = scale;
  const tick = ticks[i];
  const out: number[] = [];
  if (logBase) {
    for (let k = 2; k < Math.min(logBase, 11); k += 1) out.push(tick * k);
  } else if (scale.minorUnit) {
    const most = Math.max(1, Math.floor(MAX_TICKS / ticks.length));
    const every = Math.ceil(scale.step / scale.minorUnit / most);
    const unit = scale.minorUnit * every;
    for (let k = 1; k * unit < scale.step * (1 - 1e-9); k += 1)
      out.push(tick + k * unit);
  } else out.push(tick + scale.step / 2);
  return out.filter((v) => v < max - (max - tick) * 1e-9);
}

/**
 * A logarithmic scale (c:logBase): ticks at the powers of the base, from the
 * power at or below the data to the one at or above it. Only positive values
 * have a place; an axis over zero or less starts at 1.
 */
function computeLogScale(
  dataMin: number,
  dataMax: number,
  logBase: number,
  overrides: AxisScaleOverrides
): AxisScale {
  const positive = (v: number | undefined) =>
    v != null && Number.isFinite(v) && v > 0 ? v : undefined;
  // 1000 is 10³ although log(1000) / log(10) is a little less than 3
  const exponent = (v: number, round: (e: number) => number) => {
    const e = Math.log(v) / Math.log(logBase);
    return Math.abs(e - Math.round(e)) < 1e-9 ? Math.round(e) : round(e);
  };
  const high = positive(dataMax) ?? logBase;
  const low = positive(dataMin) ?? Math.min(1, high);
  const from = exponent(positive(overrides.min) ?? low, Math.floor);
  const to = Math.max(
    from + 1,
    exponent(positive(overrides.max) ?? high, Math.ceil)
  );
  const every = Math.ceil((to - from) / 20);
  const ticks: number[] = [];
  for (let e = from; e < to + every; e += every) {
    ticks.push(Number((logBase ** e).toPrecision(12)));
  }
  const min = positive(overrides.min) ?? ticks[0];
  let max = positive(overrides.max) ?? ticks[ticks.length - 1];
  if (max <= min) max = min * logBase;
  return { min, max, step: ticks[0], ticks, logBase };
}

/** Full Excel-like scale from raw data extents, with optional chart XML overrides. */
export function computeAxisScale(
  dataMin: number,
  dataMax: number,
  overrides?: AxisScaleOverrides
): AxisScale {
  let min = dataMin;
  let max = dataMax;
  if (!Number.isFinite(min) || !Number.isFinite(max)) {
    return { min: 0, max: 1, step: 1, ticks: [0, 1] };
  }
  if (min > max) {
    const tmp = min;
    min = max;
    max = tmp;
  }

  const logBase = finiteOverride(overrides?.logBase);
  if (logBase != null && logBase >= 2 && logBase <= 1000) {
    return computeLogScale(min, max, logBase, overrides!);
  }

  const manualMin = finiteOverride(overrides?.min);
  const manualMax = finiteOverride(overrides?.max);
  const majorUnit = finiteOverride(overrides?.majorUnit);

  let padMin = min;
  let padMax = max;
  if (manualMin != null && manualMin < padMin) padMin = manualMin;
  if (manualMax != null && manualMax > padMax) padMax = manualMax;

  const padded = getTrueMinMax(padMin, padMax);
  let axisMin = manualMin != null ? manualMin : padded.min;
  let axisMax = manualMax != null ? manualMax : padded.max;

  if (manualMin != null && manualMax != null && manualMax < manualMin) {
    if (manualMax < 0) {
      axisMax = 0;
    } else {
      axisMin = 0;
    }
  }

  if (axisMax < axisMin) {
    if (axisMax > 0) {
      axisMax = 2 * axisMin;
    } else {
      axisMin = 2 * axisMax;
    }
  }

  let step = computeAxisStep(axisMin, axisMax);
  if (majorUnit != null && majorUnit > 0) {
    const units = (axisMax - axisMin) / majorUnit;
    step = majorUnit * Math.max(1, Math.ceil(units / (MAX_TICKS - 2)));
  }

  const ticks = buildAxisTicks(axisMin, axisMax, step, {
    min: manualMin,
    max: manualMax,
  });

  // Auto bounds snap to the generated tick ends; explicit min/max stay exact.
  const plotMin = manualMin != null ? axisMin : ticks[0];
  const plotMax = manualMax != null ? axisMax : ticks[ticks.length - 1];

  return {
    min: plotMin,
    max: plotMax,
    step,
    ticks,
  };
}

/** Convenience: top tick for all-positive series (data min treated as 0). */
export function computeNiceAxisMax(dataMax: number): number {
  const scale = computeAxisScale(0, dataMax > 0 ? dataMax : 1);
  return scale.max;
}
