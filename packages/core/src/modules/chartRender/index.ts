export * from "./types";
export * from "./effects";
export * from "./axis";
export * from "./theme";
export * from "./presets";
export {
  escapeXml,
  roundSvgNumber,
  svgToDataUri,
  renderEmptyChartSvg,
  renderBarChartSvg,
  renderChartSvgFromSeries,
} from "./legacy";
export {
  renderChartSvg,
  trendlineName,
  hasChartData,
  estimateTextWidth,
  formatChartNumber,
} from "./render";
export { histogramBars } from "./special";
export { chartGroupKey } from "./groups";
export { LABELS_AT, secondaryCrossings } from "./combine";
export { formatWithCode } from "./svg";
export {
  fitTrendline,
  computeBoxStatistics,
  computeErrorAmounts,
  computeHistogramBins,
  formatCoefficient,
  sampleStdDev,
  solveLinearSystem,
} from "./stats";
export type {
  BoxStatistics,
  TrendlineFit,
  ErrorAmount,
  HistogramBin,
} from "./stats";
