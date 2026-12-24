/**
 * The chart dialogs opened from the Chart Design tab, the chart's context
 * menu and the buttons next to it: Select Data Source (./SelectDataDialog),
 * Change Chart Type (the Insert Chart dialog on the chart), Move Chart and
 * Excel's "Add … based on Series" pickers. Mounted once per workbook.
 */
import React, { useCallback, useContext, useRef, useState } from "react";
import _ from "lodash";
import {
  applyChartElement,
  Chart,
  chartSeriesStacked,
  chartToolsLocale,
  findChart,
  getChartDataRange,
  isChartSheet,
  moveChartToNewSheet,
  moveChartToObject,
  renameSheet,
  resolveChartModel,
  setChartType,
  sheetNameErrorMessage,
  validateSheetName,
} from "@lofcz/tinysheet-core";
import WorkbookContext from "../../../context";
import { ModalContext } from "../../../context/modal";
import { Button, Dialog, Radio, Select } from "../../ui";
import { activateSheetTab } from "../../SheetTab/activate";
import { InsertChartDialog } from "../../Ribbon/commands/insert/chartDialog";
import { optionByKey } from "../../Ribbon/commands/insert/chartCommon";
import { applyChartTypeOption, chartTypeOptionFor } from "../chartTypes";
import SelectDataDialog from "./SelectDataDialog";
import { closeChartDialog, useChartDialog } from "./store";
import "./dialogs.css";

/** The chart `chart` would become as variant `key` (Change Chart Type). */
export function chartAsType(
  ctx: Parameters<typeof setChartType>[0],
  chart: Chart,
  key: string
): Chart {
  const copy: Chart = _.cloneDeep(chart);
  const found = findChart(ctx, chart.id);
  const option = optionByKey(key);
  // run the model change on a copy of the chart's sheet
  const fake = {
    ...ctx,
    luckysheetfile: ctx.luckysheetfile.map((s) =>
      s.id === found?.sheet.id
        ? {
            ...s,
            charts: (s.charts ?? []).map((c) => (c.id === copy.id ? copy : c)),
          }
        : s
    ),
  };
  setChartType(fake, copy.id, option.type, option.grouping);
  applyChartTypeOption(copy, option);
  return copy;
}

/**
 * Change Chart Type: the Insert Chart dialog on the chart's data, All
 * Charts first with the chart's own variant selected.
 */
export function useChangeChartTypeDialog() {
  const { context, setContext } = useContext(WorkbookContext);
  const { showModal, hideModal } = useContext(ModalContext);
  return useCallback(
    (chartId: string) => {
      const found = findChart(context, chartId);
      if (!found) return;
      const t = chartToolsLocale(context);
      const { chart } = found;
      const current = chartTypeOptionFor(chart).key as string;
      showModal(
        <InsertChartDialog
          initialTab="all"
          initialKey={current}
          onClose={hideModal}
          change={{
            title: t.changeType.title,
            source: getChartDataRange(chart) ?? chart.source ?? null,
            previewFor: (key, width, height) => ({
              // a combination may be finer than its variant
              ...(key === current ? chart : chartAsType(context, chart, key)),
              left: 0,
              top: 0,
              width,
              height,
            }),
            onPick: (key) =>
              key !== current &&
              setContext((ctx) => {
                const f = findChart(ctx, chartId);
                if (!f) return;
                const option = optionByKey(key);
                setChartType(ctx, chartId, option.type, option.grouping);
                applyChartTypeOption(f.chart, option);
              }),
          }}
        />
      );
    },
    [context, hideModal, setContext, showModal]
  );
}

/** Move Chart: New sheet (a sheet holding only the chart) or Object in. */
const MoveChartDialog: React.FC<{ chartId: string }> = ({ chartId }) => {
  const { context, setContext, settings, refs } = useContext(WorkbookContext);
  const t = chartToolsLocale(context);
  const found = findChart(context, chartId);
  // a chart on a chart sheet: New sheet is chosen with its name (Excel)
  const onSheet = !!found && isChartSheet(found.sheet);
  const [mode, setMode] = useState<"new" | "object">(
    onSheet ? "new" : "object"
  );
  const [name, setName] = useState(() => {
    if (onSheet && found) return found.sheet.name;
    for (let n = 1; ; n += 1) {
      const candidate = t.moveChart.defaultName.replace("{n}", String(n));
      if (!validateSheetName(context, candidate)) return candidate;
    }
  });
  const worksheets = context.luckysheetfile.filter(
    (s) => s.hide !== 1 && !s.chartSheet
  );
  const [target, setTarget] = useState(
    onSheet ? (worksheets[0]?.id ?? "") : (found?.sheet.id ?? "")
  );
  if (!found) return null;
  const nameError =
    mode === "new" && name.trim()
      ? validateSheetName(
          context,
          name.trim(),
          onSheet ? found.sheet.id : undefined
        )
      : null;
  const ok = () => {
    if (mode === "new") {
      const sheetName = name.trim();
      if (!sheetName || nameError) return;
      setContext((ctx) => {
        const current = findChart(ctx, chartId);
        if (current && isChartSheet(current.sheet)) {
          // already on a chart sheet: only its name changes
          renameSheet(ctx, current.sheet.id!, sheetName);
          return;
        }
        const id = moveChartToNewSheet(ctx, settings, chartId, sheetName);
        if (!id) return;
        activateSheetTab(ctx, id, refs.globalCache);
        ctx.activeChart = chartId;
      });
    } else if (target && target !== found.sheet.id) {
      setContext((ctx) => {
        if (!moveChartToObject(ctx, chartId, target)) return;
        activateSheetTab(ctx, target, refs.globalCache);
        ctx.activeChart = chartId;
      });
    }
    closeChartDialog();
  };
  return (
    <Dialog
      open
      title={t.moveChart.title}
      onClose={closeChartDialog}
      width={460}
      className="ts-chart-data-dialog"
      data-testid="chart-move"
      footer={
        <>
          <Button onClick={closeChartDialog}>{t.selectData.cancel}</Button>
          <Button variant="primary" onClick={ok} disabled={!!nameError}>
            {t.selectData.ok}
          </Button>
        </>
      }
    >
      <p className="ts-move-chart-prompt">{t.moveChart.prompt}</p>
      <div role="radiogroup" aria-label={t.moveChart.prompt}>
        <div className="ts-move-chart-row">
          <Radio
            name="move-chart"
            checked={mode === "new"}
            onChange={() => setMode("new")}
            label={t.moveChart.newSheet}
          />
          <input
            type="text"
            className="ts-input"
            aria-label={t.moveChart.newSheet}
            value={name}
            aria-invalid={!!nameError || undefined}
            onMouseDown={() => setMode("new")}
            onChange={(e) => {
              setMode("new");
              setName(e.target.value);
            }}
          />
        </div>
        <div className="ts-move-chart-row">
          <Radio
            name="move-chart"
            checked={mode === "object"}
            onChange={() => setMode("object")}
            label={t.moveChart.objectIn}
          />
          <Select
            aria-label={t.moveChart.objectIn}
            value={target}
            options={worksheets.map((s) => ({ value: s.id!, label: s.name }))}
            onChange={(v) => {
              setMode("object");
              setTarget(v);
            }}
          />
        </div>
      </div>
      {nameError && (
        <p className="ts-chart-data-error" role="alert">
          {nameError === "duplicate"
            ? t.moveChart.nameTaken
            : sheetNameErrorMessage(context, nameError)}
        </p>
      )}
    </Dialog>
  );
};

/** Excel's "Add a Trendline based on Series:" (and error bars). */
const SeriesPickerDialog: React.FC<{
  chartId: string;
  element: "trendline" | "errorBars";
  option: string;
}> = ({ chartId, element, option }) => {
  const { context, setContext } = useContext(WorkbookContext);
  const t = chartToolsLocale(context);
  const found = findChart(context, chartId);
  // stacked series have neither trendlines nor error bars
  const eligible = found
    ? resolveChartModel(context, found.chart)
        .series.map((s, i) => ({ name: s.name, i }))
        .filter(
          ({ i }) =>
            !found.chart.series[i]?.filtered &&
            !chartSeriesStacked(found.chart, i)
        )
    : [];
  const [chosen, setPicked] = useState<number | null>(null);
  const list = useRef<HTMLDivElement>(null);
  if (!found) return null;
  const picked = chosen ?? eligible[0]?.i ?? 0;
  const move = (step: number) => {
    const at = eligible.findIndex((s) => s.i === picked) + step;
    if (!eligible[at]) return;
    setPicked(eligible[at].i);
    (list.current?.children[at] as HTMLElement | undefined)?.focus();
  };
  const ok = () => {
    setContext((ctx) => {
      const f = findChart(ctx, chartId);
      if (f) applyChartElement(f.chart, element, option, undefined, [picked]);
    });
    closeChartDialog();
  };
  return (
    <Dialog
      open
      title={
        element === "trendline"
          ? t.elements.addTrendlineTitle
          : t.elements.addErrorBarsTitle
      }
      onClose={closeChartDialog}
      width={340}
      className="ts-chart-data-dialog"
      data-testid="chart-series-picker"
      footer={
        <>
          <Button onClick={closeChartDialog}>{t.selectData.cancel}</Button>
          <Button variant="primary" onClick={ok}>
            {t.selectData.ok}
          </Button>
        </>
      }
    >
      <p className="ts-move-chart-prompt">
        {element === "trendline"
          ? t.elements.basedOnSeries
          : t.elements.errorBarsBasedOnSeries}
      </p>
      <div
        className="ts-chart-data-list"
        role="listbox"
        ref={list}
        aria-label={
          element === "trendline"
            ? t.elements.basedOnSeries
            : t.elements.errorBarsBasedOnSeries
        }
      >
        {eligible.map(({ name, i }) => (
          <div
            key={i}
            role="option"
            aria-selected={i === picked}
            tabIndex={i === picked ? 0 : -1}
            className="ts-chart-data-item"
            onClick={() => setPicked(i)}
            onDoubleClick={ok}
            onKeyDown={(e) => {
              if (e.key !== "ArrowDown" && e.key !== "ArrowUp") return;
              e.preventDefault();
              move(e.key === "ArrowDown" ? 1 : -1);
            }}
          >
            <span className="ts-chart-data-item-label">{name}</span>
          </div>
        ))}
      </div>
    </Dialog>
  );
};

/** Renders the open chart dialog. */
export const ChartDialogs: React.FC = () => {
  const request = useChartDialog();
  if (!request) return null;
  switch (request.kind) {
    case "selectData":
      return (
        <SelectDataDialog
          key={`${request.chartId}:${request.editSeries ?? ""}`}
          chartId={request.chartId}
          editSeries={request.editSeries}
          onDone={closeChartDialog}
        />
      );
    case "moveChart":
      return <MoveChartDialog chartId={request.chartId} />;
    case "seriesPicker":
      return (
        <SeriesPickerDialog
          chartId={request.chartId}
          element={request.element}
          option={request.option}
        />
      );
    default:
      return null;
  }
};

export { openChartDialog, closeChartDialog } from "./store";
export default ChartDialogs;
