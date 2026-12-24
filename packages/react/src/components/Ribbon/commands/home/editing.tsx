/**
 * Home › Editing: AutoSum (Sum, Average, Count Numbers, Max, Min, More
 * Functions…), Fill (Down, Right, Up, Left, Series…, Flash Fill), Clear
 * (All, Formats, Contents, Comments and Notes, Hyperlinks), Sort & Filter
 * and Find & Select.
 */
import React, { useContext, useState } from "react";
import {
  ArrowDown,
  ArrowDownAZ,
  ArrowDownZA,
  ArrowLeft,
  ArrowRight,
  ArrowUp,
  ArrowUpDown,
  Delete,
  Eraser,
  Funnel,
  FunnelX,
  Hash,
  Highlighter,
  ListChecks,
  ListFilter,
  ListOrdered,
  Locate,
  LocateFixed,
  MessageSquareX,
  RefreshCw,
  RemoveFormatting,
  Replace,
  Search,
  Sigma,
  SquareArrowDown,
  SquareFunction,
  StickyNote,
  Unlink,
  Unlink2,
  Zap,
} from "lucide-react";
import {
  api,
  CellMatrix,
  autoSelectionFormula,
  applyGoToSpecial,
  checkProtection,
  clearGroupedSheetsContents,
  Context,
  createFilter,
  deleteComment,
  deleteSelectedCellText,
  dropCellCache,
  fillSelectionFromEdge,
  getFlowdata,
  getGoToSpecialRanges,
  getSheetIndex,
  GoToSpecialType,
  handleClearFormat,
  isAllowEdit,
  isSheetProtected,
  jfrefreshgrid,
  locale,
  mayWriteCells,
  normalizeSelection,
  reapplyFilter,
  removeHyperlink,
  runFlashFillCommand,
  updateDropCell,
  visibleRowSpans,
} from "@lofcz/tinysheet-core";
import _ from "lodash";
import { ModalContext } from "../../../../context/modal";
import {
  Button,
  DialogShell,
  LargeButton,
  MenuButton,
  MenuItem,
  NumberInput,
  SplitButton,
} from "../../../ui";
import { InsertFunctionDialog } from "../functions";
import CustomSort from "../../../CustomSort";
import { LocationCondition } from "../../../LocationCondition";
import type { RibbonCommandProps } from "../../registry";
import { applyNow, shortcutText, sortAndReport } from "../helpers";
import {
  canReapplyFilter,
  clearFilters,
  hasFilterState,
  isFilterOn,
} from "../data";
import { deleteThreads } from "../review";
import { Home, moreLabel, useHome } from "./shared";

type Range = { row: number[]; column: number[] };

/** The selected ranges without the rows a filter hides, which Clear leaves. */
const selectionRanges = (ctx: Context): Range[] =>
  (ctx.luckysheet_select_save ?? []).flatMap(({ row, column }) =>
    visibleRowSpans(ctx, row[0], row[1]).map((span) => ({
      row: span,
      column: [...column],
    }))
  );

/** Every existing cell of the selection, clipped to the sheet. */
function eachSelectedCell(ctx: Context, fn: (r: number, c: number) => void) {
  const d = getFlowdata(ctx);
  if (!d) return;
  selectionRanges(ctx).forEach((sel) => {
    const r2 = Math.min(sel.row[1], d.length - 1);
    for (let r = Math.max(0, sel.row[0]); r <= r2; r += 1) {
      const row = d[r];
      if (row) {
        const c2 = Math.min(sel.column[1], row.length - 1);
        for (let c = Math.max(0, sel.column[0]); c <= c2; c += 1) fn(r, c);
      }
    }
  });
}

/* ---------------- AutoSum ---------------- */

export const AutoSumCommand: React.FC<RibbonCommandProps> = () => {
  const home = useHome();
  const { t, h } = home;
  const sum = (fn: string) => () =>
    home.run((ctx) =>
      autoSelectionFormula(
        ctx,
        home.input(),
        h.refs.fxInput.current,
        fn,
        h.refs.globalCache
      )
    );
  const entry = (fn: string, label: string): MenuItem => ({
    id: `autosum-${fn.toLowerCase()}`,
    label,
    hint: fn,
    onSelect: sum(fn),
  });
  const menu: MenuItem[] = [
    entry("SUM", t.sum),
    entry("AVERAGE", t.average),
    entry("COUNT", t.countNumbers),
    entry("MAX", t.max),
    entry("MIN", t.min),
    { type: "separator" },
    {
      id: "autosum-more",
      label: t.moreFunctions,
      icon: SquareFunction,
      onSelect: () =>
        h.showDialog(<InsertFunctionDialog onCancel={() => h.hideDialog()} />),
    },
  ];
  return (
    <SplitButton
      icon={Sigma}
      label={t.autoSum}
      shortcut={shortcutText(t.autoSumShortcut)}
      description={t.autoSumDescription}
      text={<span className="ts-home-label">{t.autoSum}</span>}
      arrowLabel={moreLabel(t, t.autoSum)}
      disabled={!home.editable}
      onClick={sum("SUM")}
      menu={menu}
    />
  );
};

/* ---------------- Fill ---------------- */

const hasMerge = (d: CellMatrix, { row, column }: Range) =>
  d
    .slice(row[0], row[1] + 1)
    .some((cells) =>
      cells?.slice(column[0], column[1] + 1).some((cell) => cell?.mc != null)
    );

/**
 * Fill Up / Left: the bottom row (right column) of each range into the
 * rest of it, or the cell below (to the right) of a single row (column);
 * the counterpart of the core's Ctrl+D / Ctrl+R.
 */
export function fillSelectionTowards(ctx: Context, direction: "up" | "left") {
  const d = getFlowdata(ctx);
  const sels = ctx.luckysheet_select_save;
  if (!d || !sels?.length) return false;
  if (!checkProtection(ctx, "editCells") || !isAllowEdit(ctx)) return false;
  const ranges = _.cloneDeep(sels);
  let done = false;
  ranges.forEach((sel) => {
    const [r1, r2] = sel.row;
    const [c1, c2] = sel.column;
    let copyRange: Range;
    let applyRange: Range;
    if (direction === "up") {
      if (r1 === r2) {
        if (r2 + 1 >= d.length) return;
        copyRange = { row: [r2 + 1, r2 + 1], column: [c1, c2] };
        applyRange = { row: [r1, r2], column: [c1, c2] };
      } else {
        copyRange = { row: [r2, r2], column: [c1, c2] };
        applyRange = { row: [r1, r2 - 1], column: [c1, c2] };
      }
    } else if (c1 === c2) {
      if (c2 + 1 >= (d[0]?.length ?? 0)) return;
      copyRange = { row: [r1, r2], column: [c2 + 1, c2 + 1] };
      applyRange = { row: [r1, r2], column: [c1, c2] };
    } else {
      copyRange = { row: [r1, r2], column: [c2, c2] };
      applyRange = { row: [r1, r2], column: [c1, c2 - 1] };
    }
    if (hasMerge(d, copyRange) || hasMerge(d, applyRange)) return;
    dropCellCache.copyRange = copyRange;
    dropCellCache.applyRange = applyRange;
    dropCellCache.direction = direction;
    dropCellCache.applyType = "0";
    dropCellCache.ctrlKey = false;
    updateDropCell(ctx);
    done = true;
  });
  ctx.luckysheet_select_save = normalizeSelection(ctx, ranges);
  return done;
}

type SeriesOptions = {
  byRows: boolean;
  growth: boolean;
  step: number;
  stop: number | null;
};

/**
 * Fill › Series: each row (or column) of the selected ranges continues from
 * its first cell, adding (Linear) or multiplying by (Growth) the step, up to
 * the stop value, in the number format of the first cell. Rows a filter hides
 * count but keep their cells, as when the fill handle is dragged.
 */
export function fillSeries(ctx: Context, opts: SeriesOptions) {
  const d = getFlowdata(ctx);
  const ranges = ctx.luckysheet_select_save;
  if (!d || !ranges?.length || !mayWriteCells(ctx, ranges)) return;
  ranges.forEach(({ row: [r1, r2], column: [c1, c2] }) => {
    const visible = new Set(
      visibleRowSpans(ctx, r1, r2).flatMap(([a, b]) => _.range(a, b + 1))
    );
    const lines = opts.byRows ? _.range(r1, r2 + 1) : _.range(c1, c2 + 1);
    lines.forEach((line) => {
      const first = opts.byRows ? d[line]?.[c1] : d[r1]?.[line];
      const start = Number(first?.v);
      if (
        first?.v == null ||
        first.v === "" ||
        typeof first.v === "boolean" ||
        first.ct?.t === "s" ||
        !Number.isFinite(start)
      ) {
        return;
      }
      // a growth series with a step below 1 comes down to its stop value
      const falls = opts.growth ? Math.abs(opts.step) < 1 : opts.step < 0;
      const size = (v: number) => (opts.growth ? Math.abs(v) : v);
      const count = opts.byRows ? c2 - c1 : r2 - r1;
      for (let i = 1; i <= count; i += 1) {
        const value = opts.growth
          ? start * opts.step ** i
          : start + opts.step * i;
        // past the largest number a cell holds
        if (!Number.isFinite(value)) break;
        if (opts.stop != null) {
          const [at, stop] = [size(value), size(opts.stop)];
          if (falls ? at < stop : at > stop) break;
        }
        const r = opts.byRows ? line : r1 + i;
        const c = opts.byRows ? c1 + i : line;
        const mc = d[r]?.[c]?.mc;
        if (visible.has(r) && (!mc || mc.rs != null)) {
          const v = Number(value.toPrecision(15));
          delete d[r][c]?.qp;
          api.setCellValue(ctx, r, c, first.ct ? { v, ct: first.ct } : v, null);
        }
      }
    });
  });
  jfrefreshgrid(ctx, d, ranges);
}

const SeriesDialog: React.FC<{ home: Home }> = ({ home }) => {
  const { hideModal } = useContext(ModalContext);
  const { t } = home;
  const sel = home.context.luckysheet_select_save?.[0];
  const rows = sel ? sel.row[1] - sel.row[0] + 1 : 1;
  const cols = sel ? sel.column[1] - sel.column[0] + 1 : 1;
  const [byRows, setByRows] = useState(cols > rows);
  const [growth, setGrowth] = useState(false);
  const [step, setStep] = useState(1);
  const [stop, setStop] = useState<string>("");
  const close = () => {
    hideModal();
    home.h.focusSheet();
  };
  const ok = () => {
    close();
    const stopValue =
      stop.trim() === "" ? null : Number(stop.trim().replace(",", "."));
    home.run((ctx) =>
      fillSeries(ctx, {
        byRows,
        growth,
        step,
        stop: Number.isFinite(stopValue as number) ? stopValue : null,
      })
    );
  };
  const radio = (
    name: string,
    checked: boolean,
    label: string,
    onChange: () => void
  ) => (
    <label className="ts-home-radio">
      <input type="radio" name={name} checked={checked} onChange={onChange} />
      <span>{label}</span>
    </label>
  );
  return (
    <DialogShell
      title={t.seriesTitle}
      width={360}
      onClose={close}
      onConfirm={ok}
      footer={
        <>
          <Button onClick={close}>{t.cancel}</Button>
          <Button variant="primary" onClick={ok}>
            {t.ok}
          </Button>
        </>
      }
    >
      <div className="ts-home-series">
        <fieldset>
          <legend>{t.seriesIn}</legend>
          {radio("series-in", byRows, t.seriesRows, () => setByRows(true))}
          {radio("series-in", !byRows, t.seriesColumns, () => setByRows(false))}
        </fieldset>
        <fieldset>
          <legend>{t.seriesType}</legend>
          {radio("series-type", !growth, t.seriesLinear, () =>
            setGrowth(false)
          )}
          {radio("series-type", growth, t.seriesGrowth, () => setGrowth(true))}
        </fieldset>
        <label className="ts-home-series-field">
          <span>{t.stepValue}</span>
          <NumberInput
            aria-label={t.stepValue}
            value={step}
            step={1}
            precision={10}
            onChange={setStep}
            width={120}
          />
        </label>
        <label className="ts-home-series-field">
          <span>{t.stopValue}</span>
          <input
            className="ts-home-plain-input"
            aria-label={t.stopValue}
            value={stop}
            onChange={(e) => setStop(e.target.value)}
          />
        </label>
      </div>
    </DialogShell>
  );
};

export const FillCommand: React.FC<RibbonCommandProps> = () => {
  const home = useHome();
  const { t } = home;
  const { showModal } = useContext(ModalContext);
  const menu: MenuItem[] = [
    {
      id: "fill-down",
      label: t.fillDown,
      icon: ArrowDown,
      shortcut: shortcutText(t.fillDownShortcut),
      onSelect: () => home.run((ctx) => fillSelectionFromEdge(ctx, "down")),
    },
    {
      id: "fill-right",
      label: t.fillRight,
      icon: ArrowRight,
      shortcut: shortcutText(t.fillRightShortcut),
      onSelect: () => home.run((ctx) => fillSelectionFromEdge(ctx, "right")),
    },
    {
      id: "fill-up",
      label: t.fillUp,
      icon: ArrowUp,
      onSelect: () => home.run((ctx) => fillSelectionTowards(ctx, "up")),
    },
    {
      id: "fill-left",
      label: t.fillLeft,
      icon: ArrowLeft,
      onSelect: () => home.run((ctx) => fillSelectionTowards(ctx, "left")),
    },
    { type: "separator" },
    {
      id: "fill-series",
      label: t.fillSeries,
      icon: ListOrdered,
      onSelect: () => showModal(<SeriesDialog home={home} />),
    },
    {
      id: "fill-flash",
      label: t.flashFill,
      icon: Zap,
      shortcut: shortcutText(t.flashFillShortcut),
      onSelect: () =>
        home.run((ctx) => {
          runFlashFillCommand(ctx);
        }),
    },
  ];
  return (
    <MenuButton
      icon={SquareArrowDown}
      label={t.fill}
      description={t.fillDescription2}
      text={<span className="ts-home-label">{t.fill}</span>}
      disabled={!home.editable}
      menu={menu}
    />
  );
};

/* ---------------- Clear ---------------- */

/** The notes of the selection; `deleteThreads` runs it with the comments. */
function clearNotes(ctx: Context, home: Home) {
  const d = getFlowdata(ctx);
  if (!d) return;
  eachSelectedCell(ctx, (r, c) => {
    if (d[r][c]?.ps) deleteComment(ctx, home.h.refs.globalCache, r, c);
  });
}

/** The keys ("r_c") of a sheet's per-cell map that lie in the selection. */
function selectedKeys(ctx: Context, map: Record<string, unknown>) {
  const ranges = (ctx.luckysheet_select_save ?? []).map(({ row, column }) => ({
    column,
    rows: new Set(
      visibleRowSpans(ctx, row[0], row[1]).flatMap(([a, b]) =>
        _.range(a, b + 1)
      )
    ),
  }));
  return Object.keys(map).filter((key) => {
    const [r, c] = key.split("_").map(Number);
    return ranges.some(
      ({ rows, column }) => c >= column[0] && c <= column[1] && rows.has(r)
    );
  });
}

function clearValidation(ctx: Context) {
  const index = getSheetIndex(ctx, ctx.currentSheetId);
  const rules =
    index == null ? null : ctx.luckysheetfile[index].dataVerification;
  // a protected sheet lets no validation change
  if (!rules || isSheetProtected(ctx)) return;
  selectedKeys(ctx, rules).forEach((key) => delete rules[key]);
}

function clearHyperlinks(ctx: Context, removeFormatting: boolean) {
  const index = getSheetIndex(ctx, ctx.currentSheetId);
  if (index == null) return;
  const links = ctx.luckysheetfile[index].hyperlink;
  if (!links) return;
  const keys = selectedKeys(ctx, links);
  if (removeFormatting) {
    keys.forEach((key) => {
      const [r, c] = key.split("_").map(Number);
      removeHyperlink(ctx, r, c);
    });
    return;
  }
  if (!checkProtection(ctx, "insertHyperlinks") || !isAllowEdit(ctx)) return;
  ctx.luckysheetfile[index].hyperlink = _.omit(links, keys);
}

export const ClearCommand: React.FC<RibbonCommandProps> = () => {
  const home = useHome();
  const { t } = home;
  const { generalDialog } = locale(home.context);
  const { h } = home;
  /** Clears the contents; the recipe tells whether that was allowed. */
  const clearContents = (
    apply: (recipe: (ctx: Context) => boolean) => void
  ) => {
    let msg = "";
    apply((ctx) => {
      msg = deleteSelectedCellText(ctx);
      if (msg !== "success") return false;
      clearGroupedSheetsContents(ctx);
      jfrefreshgrid(ctx, null, undefined);
      return true;
    });
    h.focusSheet();
    if (msg === "partMC") home.alert(generalDialog.partiallyError);
    else if (msg === "allowEdit") home.alert(generalDialog.readOnlyError);
  };
  const ranges = () => selectionRanges(home.context);
  const menu: MenuItem[] = [
    {
      id: "clear-all",
      label: t.clearAll,
      icon: Eraser,
      onSelect: () =>
        clearContents((recipe) => {
          const cleared = ranges();
          deleteThreads(h, cleared, (ctx) => {
            if (!recipe(ctx)) {
              // refused: the comments stay as well
              cleared.length = 0;
              return;
            }
            handleClearFormat(ctx);
            clearValidation(ctx);
            clearNotes(ctx, home);
            clearHyperlinks(ctx, false);
          });
        }),
    },
    {
      id: "clear-formats",
      label: t.clearFormats,
      icon: RemoveFormatting,
      onSelect: () => home.run(handleClearFormat),
    },
    {
      id: "clear-contents",
      label: t.clearContents,
      icon: Delete,
      shortcut: "Del",
      onSelect: () => clearContents((recipe) => applyNow(h, recipe)),
    },
    {
      id: "clear-comments",
      label: t.clearComments,
      icon: MessageSquareX,
      onSelect: () => {
        deleteThreads(h, ranges(), (ctx) => clearNotes(ctx, home));
        h.focusSheet();
      },
    },
    {
      id: "clear-hyperlinks",
      label: t.clearHyperlinks,
      icon: Unlink,
      onSelect: () => home.run((ctx) => clearHyperlinks(ctx, false)),
    },
    {
      id: "remove-hyperlinks",
      label: t.removeHyperlinks,
      icon: Unlink2,
      onSelect: () => home.run((ctx) => clearHyperlinks(ctx, true)),
    },
  ];
  return (
    <MenuButton
      icon={Eraser}
      label={t.clear}
      description={t.clearDescription}
      text={<span className="ts-home-label">{t.clear}</span>}
      disabled={!home.editable}
      menu={menu}
    />
  );
};

/* ---------------- Sort & Filter ---------------- */

export const SortFilterCommand: React.FC<RibbonCommandProps> = ({ size }) => {
  const home = useHome();
  const { t, h, context } = home;
  const sort = (asc: boolean) => () => sortAndReport(h, asc, home.alert);
  const menu: MenuItem[] = [
    {
      id: "sort-az",
      label: t.sortAZ,
      icon: ArrowDownAZ,
      onSelect: sort(true),
    },
    {
      id: "sort-za",
      label: t.sortZA,
      icon: ArrowDownZA,
      onSelect: sort(false),
    },
    {
      id: "sort-custom",
      label: t.customSort,
      icon: ArrowUpDown,
      onSelect: () => h.showDialog(<CustomSort />),
    },
    { type: "separator" },
    {
      id: "filter-toggle",
      label: t.filter,
      icon: Funnel,
      checked: isFilterOn(context),
      shortcut: shortcutText(t.filterShortcut),
      onSelect: () => home.run((ctx) => createFilter(ctx)),
    },
    {
      id: "filter-clear",
      label: t.clearFilter,
      icon: FunnelX,
      disabled: !hasFilterState(context),
      onSelect: () => home.run(clearFilters),
    },
    {
      id: "filter-reapply",
      label: t.reapply,
      icon: RefreshCw,
      disabled: !canReapplyFilter(context),
      onSelect: () => home.run((ctx) => reapplyFilter(ctx)),
    },
  ];
  const Comp = size === "small" ? MenuButton : LargeButton;
  return (
    <Comp
      icon={ListFilter}
      label={t.sortFilter}
      description={t.sortFilterDescription}
      disabled={!home.editable}
      menu={menu}
    />
  );
};

/* ---------------- Find & Select ---------------- */

export const FindSelectCommand: React.FC<RibbonCommandProps> = ({ size }) => {
  const home = useHome();
  const { t, h } = home;
  const special = (type: GoToSpecialType) => () => {
    if (getGoToSpecialRanges(home.context, type).length === 0) {
      home.alert(t.noCellsFound);
      return;
    }
    home.run((ctx) => {
      applyGoToSpecial(ctx, type);
    });
  };
  const menu: MenuItem[] = [
    {
      id: "find",
      label: t.find,
      icon: Search,
      shortcut: shortcutText(t.findShortcut),
      onSelect: () =>
        home.h.setContext(
          (ctx) => {
            ctx.showSearch = true;
            ctx.showReplace = false;
          },
          { noHistory: true }
        ),
    },
    {
      id: "replace",
      label: t.replace,
      icon: Replace,
      shortcut: shortcutText(t.replaceShortcut),
      onSelect: () =>
        home.h.setContext(
          (ctx) => {
            ctx.showSearch = true;
            ctx.showReplace = true;
          },
          { noHistory: true }
        ),
    },
    {
      id: "go-to",
      label: t.goTo,
      icon: Locate,
      shortcut: shortcutText(t.goToShortcut),
      onSelect: () =>
        home.h.setContext(
          (ctx) => {
            ctx.showGoTo = true;
          },
          { noHistory: true }
        ),
    },
    {
      id: "go-to-special",
      label: t.goToSpecial,
      icon: LocateFixed,
      onSelect: () => h.showDialog(<LocationCondition />),
    },
    { type: "separator" },
    {
      id: "select-formulas",
      label: t.selectFormulas,
      icon: SquareFunction,
      onSelect: special("formulas"),
    },
    {
      id: "select-notes",
      label: t.selectNotes,
      icon: StickyNote,
      onSelect: special("notes"),
    },
    {
      id: "select-conditional",
      label: t.selectConditional,
      icon: Highlighter,
      onSelect: special("conditionalFormats"),
    },
    {
      id: "select-constants",
      label: t.selectConstants,
      icon: Hash,
      onSelect: special("constants"),
    },
    {
      id: "select-validation",
      label: t.selectValidation,
      icon: ListChecks,
      onSelect: special("dataValidation"),
    },
  ];
  const Comp = size === "small" ? MenuButton : LargeButton;
  return (
    <Comp
      icon={Search}
      label={t.findSelect}
      description={t.findSelectDescription}
      menu={menu}
    />
  );
};
