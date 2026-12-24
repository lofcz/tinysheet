import {
  defaultContext,
  defaultSettings,
  Settings,
  Context,
  initSheetIndex,
  CellWithRowAndCol,
  GlobalCache,
  Sheet as SheetType,
  handleGlobalKeyDown,
  shortcutLetter,
  getRowColShortcutOp,
  applyRowColShortcutOp,
  canApplyRowColSteps,
  rowColShortcutSteps,
  withUndoGroup,
  getSheetIndex,
  handlePaste,
  isAllowEdit,
  normalizeSelection,
  selectionCache,
  patchToOp,
  Op,
  ensureSheetIndex,
  CellMatrix,
  insertRowCol,
  locale,
  groupValuesRefresh,
  setFormulaCellInfoMap,
  sizeSourceMatrix,
  expandCellData,
  mirrorGroupedSheetEdits,
  produceWithHistory,
  popHistoryGroup,
  applyUndoSteps,
  applyRedoSteps,
  applyContextPatches,
  beginUndoGroup,
  filterPatch,
  flushRecalc,
  hasPendingRecalc,
  runRecalcSlice,
  setRecalcScheduler,
  defaultCurrencySymbol,
} from "@lofcz/tinysheet-core";
import type { History, ThemeSetting } from "@lofcz/tinysheet-core";
import { flushSync } from "react-dom";
import React, {
  useMemo,
  useState,
  useCallback,
  useEffect,
  useRef,
  useImperativeHandle,
  useLayoutEffect,
} from "react";
import "./index.css";
import { enablePatches, Patch } from "immer";
import _ from "lodash";
import Sheet from "../Sheet";
import { RefValues, SetContextOptions } from "../../context";
import {
  TrackedScope,
  WorkbookApi,
  WorkbookProvider,
  WorkbookStore,
} from "../../context/store";
import { Ribbon } from "../Ribbon";
import { SidePaneProvider, SidePaneSlot } from "../SidePane";
import FxEditor from "../FxEditor";
import SheetTab from "../SheetTab";
import ContextMenu from "../ContextMenu";
import SVGDefines from "../SVGDefines";
import SheetTabContextMenu from "../ContextMenu/SheetTab";
import DataToolsLayer from "../DataVerification/DataToolsLayer";
import { generateAPIs } from "./api";
import { selectionInside } from "./selection";
import { ModalProvider } from "../../context/modal";
import FilterMenu from "../ContextMenu/FilterMenu";
import FormatCells from "../FormatCells";
import SheetList from "../SheetList";
import StatusBar from "../StatusBar";
import ViewControls from "../StatusBar/ViewControls";
import { useResolvedTheme } from "../../hooks/useResolvedTheme";

enablePatches();

// Prop-less children as constant elements: React skips them when the
// Workbook re-renders, and the TrackedScope around each re-renders them only
// for the context fields they read.
const RIBBON = <Ribbon />;
const FX_EDITOR = <FxEditor />;
const SHEET_TAB = <SheetTab />;
const SHEET_LIST = <SheetList />;
const CONTEXT_MENU = <ContextMenu />;
const FILTER_MENU = <FilterMenu />;
const SHEET_TAB_CONTEXT_MENU = <SheetTabContextMenu />;
const DATA_TOOLS_LAYER = <DataToolsLayer />;
const FORMAT_CELLS = <FormatCells />;
const STATUS_BAR = <StatusBar />;
const VIEW_CONTROLS = <ViewControls />;

export type WorkbookInstance = ReturnType<typeof generateAPIs>;

type AdditionalProps = {
  onChange?: (data: SheetType[]) => void;
  onOp?: (op: Op[]) => void;
  /**
   * The user picked a theme with the toolbar's theme switch. Uncontrolled
   * workbooks (no `theme` prop) have already switched; a controlled one
   * shows the new theme once the host passes it back as `theme`.
   */
  onThemeChange?: (theme: ThemeSetting) => void;
};

/** Run `cb` when the browser is idle (after paint); returns a canceller. */
function scheduleIdle(cb: () => void) {
  const w: any = typeof window !== "undefined" ? window : undefined;
  if (w?.requestIdleCallback) {
    const id = w.requestIdleCallback(cb, { timeout: 500 });
    return () => w.cancelIdleCallback(id);
  }
  const id = setTimeout(cb, 1);
  return () => clearTimeout(id);
}

const triggerGroupValuesRefresh = (ctx: Context) => {
  if (ctx.groupValuesRefreshData.length > 0) {
    groupValuesRefresh(ctx);
  }
};

const concatProducer = (...producers: ((ctx: Context) => void)[]) => {
  return (ctx: Context) => {
    producers.forEach((producer) => {
      producer(ctx);
    });
  };
};

function shallowEqualProps(
  a: Record<string, unknown> | null,
  b: Record<string, unknown>
) {
  if (!a) return false;
  const ka = Object.keys(a);
  if (ka.length !== Object.keys(b).length) return false;
  return ka.every(
    (k) => Object.prototype.hasOwnProperty.call(b, k) && Object.is(a[k], b[k])
  );
}

const TEXT_FIELD =
  'textarea, [contenteditable="true"], input:not([type="button"]):not([type="checkbox"]):not([type="radio"]):not([type="range"]):not([type="color"])';

/** A field with a text of its own (a dialog, the ribbon) to undo in. */
function isOtherTextField(
  target: EventTarget | null,
  ...editors: (HTMLElement | null)[]
) {
  return (
    target instanceof Element &&
    !editors.some((el) => el?.contains(target)) &&
    target.closest(TEXT_FIELD) != null
  );
}

/**
 * Programs copy text together with a picture of it (Word, Excel). CellImages
 * takes the pictures copied alone; the text of the others goes into the cells.
 */
function pastedText(e: ClipboardEvent, clipboardData: DataTransfer | null) {
  if (!clipboardData?.files?.length || !clipboardData.getData("text/plain"))
    return e;
  return {
    preventDefault: () => e.preventDefault(),
    clipboardData: {
      getData: (type: string) => clipboardData.getData(type),
    },
  } as ClipboardEvent;
}

const Workbook = React.forwardRef<WorkbookInstance, Settings & AdditionalProps>(
  ({ onChange, onOp, onThemeChange, data: originalData, ...props }, ref) => {
    const globalCache = useRef<GlobalCache>({ undoList: [], redoList: [] });
    const cellInput = useRef<HTMLDivElement>(null);
    const fxInput = useRef<HTMLDivElement>(null);
    const canvas = useRef<HTMLCanvasElement>(null);
    const scrollbarX = useRef<HTMLDivElement>(null);
    const scrollbarY = useRef<HTMLDivElement>(null);
    const cellArea = useRef<HTMLDivElement>(null);
    const workbookContainer = useRef<HTMLDivElement>(null);

    const refs: RefValues = useMemo(
      () => ({
        globalCache: globalCache.current,
        cellInput,
        fxInput,
        canvas,
        scrollbarX,
        scrollbarY,
        cellArea,
        workbookContainer,
      }),
      []
    );

    // Lazy initializer: defaultContext builds a FormulaCache (and with it a
    // Chevrotain parser), which is far too expensive to evaluate and throw
    // away on every Workbook render.
    const [context, setContext] = useState(() => defaultContext(refs));
    const { info } = locale(context);

    // Recompute when any prop changes, including props added or removed after
    // mount (a values-array dependency list would change length and be
    // ignored by React).
    const settingsProps = useRef<typeof props | null>(null);
    const settingsVersion = useRef(0);
    if (!shallowEqualProps(settingsProps.current, props)) {
      settingsProps.current = props;
      settingsVersion.current += 1;
    }
    const propSettings = useMemo(
      () => _.assign(_.cloneDeep(defaultSettings), props) as Required<Settings>,
      // eslint-disable-next-line react-hooks/exhaustive-deps
      [settingsVersion.current]
    );

    // Colour theme: controlled by the `theme` prop when it is set, otherwise
    // workbook state that starts from `defaultTheme` and follows the
    // toolbar's theme switch. `settings.theme` is always the one in effect.
    const [uncontrolledTheme, setUncontrolledTheme] = useState<ThemeSetting>(
      () => props.defaultTheme ?? defaultSettings.defaultTheme
    );
    const controlledTheme = props.theme;
    const themeSetting: ThemeSetting = controlledTheme ?? uncontrolledTheme;
    const mergedSettings = useMemo(
      () =>
        propSettings.theme === themeSetting
          ? propSettings
          : { ...propSettings, theme: themeSetting },
      [propSettings, themeSetting]
    );
    const onThemeChangeRef = useRef(onThemeChange);
    onThemeChangeRef.current = onThemeChange;
    const themeControlled = controlledTheme != null;
    const setTheme = useCallback(
      (theme: ThemeSetting) => {
        if (!themeControlled) setUncontrolledTheme(theme);
        onThemeChangeRef.current?.(theme);
      },
      [themeControlled]
    );

    // Keep hooks on a ref so selection / settings effects do not re-subscribe
    // (or re-run the heavy sheet init) when the parent passes a new hooks
    // object identity with the same callbacks.
    const hooksRef = useRef(mergedSettings.hooks);
    hooksRef.current = mergedSettings.hooks;

    // Expands a sheet's celldata into its data matrix (see expandCellData:
    // frozen rows keep immer from walking every cell on the next produce).
    const initSheetData = useCallback(
      (
        draftCtx: Context,
        newData: SheetType,
        index: number
      ): CellMatrix | null => {
        const expandedData = expandCellData(
          newData,
          draftCtx.defaultrowNum,
          draftCtx.defaultcolumnNum
        );
        const target = draftCtx.luckysheetfile[index];
        target.data = expandedData;
        delete target.celldata;
        return expandedData;
      },
      []
    );

    // On refs: a host usually passes new functions with each render, which
    // must neither start the workbook's effects nor report anything again.
    const onOpRef = useRef(onOp);
    onOpRef.current = onOp;
    const onChangeRef = useRef(onChange);
    onChangeRef.current = onChange;

    const emitOp = useCallback(
      (
        ctx: Context,
        patches: Patch[],
        options?: SetContextOptions,
        undo: boolean = false
      ) => {
        onOpRef.current?.(patchToOp(ctx, patches, options, undo));
      },
      []
    );

    const setContextWithProduce = useCallback(
      (recipe: (ctx: Context) => void, options: SetContextOptions = {}) => {
        // the undo group is read now: React may run the updater later
        const group = globalCache.current.undoGroup?.id;
        // React may call this updater again: twice for the same state
        // (StrictMode), or on top of an update that was still pending when it
        // first ran ("rebasing"). The edit must stay one undo step and one op.
        let memo: { input: Context; output: Context } | null = null;
        let step: History | undefined;
        let emitted = false;
        setContext((ctx_) => {
          if (memo?.input === ctx_) return memo.output;
          const { result, recorded } = produceWithHistory(
            ctx_,
            concatProducer(
              recipe,
              // grouped sheets: repeat the edit on every grouped sheet
              (draft) => mirrorGroupedSheetEdits(ctx_, draft),
              triggerGroupValuesRefresh
            ),
            options,
            globalCache.current,
            group
          );
          // a re-run replaces the step its earlier run recorded
          if (step) {
            const { undoList } = globalCache.current;
            const i = undoList.lastIndexOf(step);
            if (i >= 0) undoList.splice(i, 1);
          }
          step = recorded;
          if (recorded && !emitted) {
            emitted = true;
            emitOp(result, recorded.patches, recorded.options);
          }
          memo = { input: ctx_, output: result };
          return result;
        });
      },
      [emitOp]
    );

    // Time-sliced recalculation (core recalcScheduler.ts): a long
    // recalculation evaluates what fits in a frame's budget and queues the
    // rest, which runs here one slice per animation frame. Slices change
    // formula values only: no undo step, but collaborators get the ops.
    const slicePosted = useRef(false);
    const runRecalcSliceUpdate = useCallback(
      (unlimited = false) => {
        // The slice is taken off the queue when it first runs. React may call
        // the updater again: for the same state (StrictMode) it gives the
        // same result, on top of another update the values are carried over.
        let first: { input: Context; output: Context; patches: Patch[] };
        setContext((ctx_) => {
          if (first?.input === ctx_) return first.output;
          if (first) return applyContextPatches(ctx_, first.patches);
          if (!hasPendingRecalc(ctx_) && ctx_.recalcProgress === undefined) {
            return ctx_;
          }
          const { result, patches } = produceWithHistory(
            ctx_,
            (draft) => {
              if (unlimited) flushRecalc(draft);
              else runRecalcSlice(draft);
              triggerGroupValuesRefresh(draft);
            },
            { noHistory: true },
            globalCache.current
          );
          first = { input: ctx_, output: result, patches };
          const ops = filterPatch(patches);
          if (ops.length > 0) emitOp(result, ops);
          return result;
        });
      },
      [emitOp]
    );
    // on a ref: a queued slice survives a new `onOp`
    const runRecalcSliceRef = useRef(runRecalcSliceUpdate);
    runRecalcSliceRef.current = runRecalcSliceUpdate;
    useEffect(() => {
      // A macrotask per slice: input events and paints get in between
      // slices (a slice is ~8 ms), without waiting a frame for each.
      let channel: MessageChannel | null = null;
      let cancelled = false;
      const run = () => {
        if (cancelled) return;
        slicePosted.current = false;
        runRecalcSliceRef.current();
      };
      if (typeof MessageChannel !== "undefined") {
        channel = new MessageChannel();
        channel.port1.onmessage = run;
      }
      const post = () => {
        if (slicePosted.current) return;
        slicePosted.current = true;
        if (channel) channel.port2.postMessage(null);
        else setTimeout(run, 0);
      };
      setRecalcScheduler(context, post);
      // queued before an effect re-run (StrictMode): nobody asks again
      if (hasPendingRecalc(context)) post();
      return () => {
        cancelled = true;
        slicePosted.current = false;
        setRecalcScheduler(context, null);
        if (channel) channel.port1.onmessage = null;
      };
      // the formula cache lives as long as the workbook
      // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [context.formulaCache]);

    // Latest committed context, for API calls that must see the result of a
    // synchronous flush (getCellValue while a recalculation is queued).
    const latestContext = useRef(context);
    latestContext.current = context;
    const flushRecalcNow = useCallback(() => {
      if (!hasPendingRecalc(latestContext.current))
        return latestContext.current;
      flushSync(() => runRecalcSliceUpdate(true));
      return latestContext.current;
    }, [runRecalcSliceUpdate]);

    // React may call the updater again (see setContextWithProduce): the steps
    // are reported once.
    const applySteps = useCallback(
      (steps: History[], undo: boolean) => {
        let memo: { input: Context; output: Context } | null = null;
        let emitted = false;
        setContext((ctx_) => {
          if (memo?.input === ctx_) return memo.output;
          const step = (undo ? applyUndoSteps : applyRedoSteps)(ctx_, steps);
          if (!emitted) {
            emitted = true;
            step.applied.forEach(({ patches, options }) => {
              emitOp(step.context, patches, options, undo);
            });
          }
          memo = { input: ctx_, output: step.context };
          return step.context;
        });
      },
      [emitOp]
    );

    const handleUndo = useCallback(() => {
      // the lists are updated here, not in the updater (which React may call
      // more than once)
      const steps = popHistoryGroup(globalCache.current.undoList);
      if (steps.length === 0) return;
      globalCache.current.redoList.push(...steps);
      applySteps(steps, true);
    }, [applySteps]);

    const handleRedo = useCallback(() => {
      const steps = popHistoryGroup(globalCache.current.redoList);
      if (steps.length === 0) return;
      globalCache.current.undoList.push(...steps);
      applySteps(steps, false);
    }, [applySteps]);

    // the user's undo and redo (the host's go through the API)
    const undoByUser = useCallback(() => {
      if (latestContext.current.allowEdit !== false) handleUndo();
    }, [handleUndo]);
    const redoByUser = useCallback(() => {
      if (latestContext.current.allowEdit !== false) handleRedo();
    }, [handleRedo]);

    useEffect(() => {
      if (context.luckysheet_select_save != null) {
        hooksRef.current?.afterSelectionChange?.(
          context.currentSheetId,
          _.last(context.luckysheet_select_save)!
        );
      }
    }, [context.currentSheetId, context.luckysheet_select_save]);

    // Sync hooks onto context without re-running the full sheet-init effect.
    useEffect(() => {
      setContextWithProduce(
        (draftCtx) => {
          if (draftCtx.hooks === hooksRef.current) return;
          draftCtx.hooks = hooksRef.current;
        },
        { noHistory: true }
      );
    }, [mergedSettings.hooks, setContextWithProduce]);

    const workbookApi: WorkbookApi = useMemo(
      () => ({
        setContext: setContextWithProduce,
        settings: mergedSettings,
        handleUndo: undoByUser,
        handleRedo: redoByUser,
        setTheme,
        refs,
      }),
      [
        redoByUser,
        undoByUser,
        mergedSettings,
        refs,
        setContextWithProduce,
        setTheme,
      ]
    );
    const providerValue = useMemo(
      () => ({ context, ...workbookApi }),
      [context, workbookApi]
    );

    // Components below a TrackedScope subscribe to this store and re-render
    // only for the context fields they read (the Workbook itself, the Sheet
    // canvas and unscoped consumers still see every update).
    const storeRef = useRef<WorkbookStore | null>(null);
    if (storeRef.current == null) {
      storeRef.current = new WorkbookStore(context, workbookApi);
    }
    const store = storeRef.current;
    store.update(context, workbookApi);
    useLayoutEffect(() => {
      store.emit();
    });

    useEffect(() => {
      if (!_.isEmpty(context.luckysheetfile)) {
        onChangeRef.current?.(context.luckysheetfile);
      }
    }, [context.luckysheetfile]);

    useEffect(() => {
      setContextWithProduce(
        (draftCtx) => {
          draftCtx.defaultcolumnNum = mergedSettings.column;
          draftCtx.defaultrowNum = mergedSettings.row;
          draftCtx.defaultFontSize = mergedSettings.defaultFontSize;
          draftCtx.defaultFontFamily = mergedSettings.defaultFontFamily;
          if (_.isEmpty(draftCtx.luckysheetfile)) {
            // Shallow copies: ensureSheetIndex fills in ids and status.
            // (Running it through produce would deep-freeze every cell of
            // every sheet, which dominated load time for big workbooks.)
            const newData = originalData.map((sheet) => ({ ...sheet }));
            ensureSheetIndex(newData, mergedSettings.generateSheetId);
            // a workbook shows at least one sheet
            if (newData.every((sheet) => sheet.hide === 1)) {
              const active = newData.find((sheet) => sheet.status === 1);
              if (active) active.hide = 0;
            }
            newData.forEach((sheet) => {
              const sized = sizeSourceMatrix(
                sheet.data,
                mergedSettings.row,
                mergedSettings.column
              );
              if (sized && sized !== sheet.data) {
                sheet.data = sized;
                sheet.row = sized.length;
                sheet.column = sized[0].length;
              }
              // Imported outside borders can contain two entries per row.
              // Like cell rows, this immutable list is copied on write; do not
              // recursively freeze 100k border records on the first commit.
              if (sheet.config?.borderInfo) {
                sheet.config = {
                  ...sheet.config,
                  borderInfo: Object.freeze(
                    sheet.config.borderInfo.slice()
                  ) as any[],
                };
              }
              // pending sheets keep their celldata until expanded; a frozen
              // copy spares immer from walking it
              if (sheet.celldata && _.isEmpty(sheet.data)) {
                sheet.celldata = Object.freeze(
                  sheet.celldata.slice()
                ) as CellWithRowAndCol[];
              }
            });
            draftCtx.luckysheetfile = newData;
            // Only the sheet shown first is expanded here, below; the others
            // are expanded after the first paint (see expandPendingSheets).
          }
          if (mergedSettings.devicePixelRatio > 0) {
            draftCtx.devicePixelRatio = mergedSettings.devicePixelRatio;
          }
          draftCtx.lang = mergedSettings.lang;
          draftCtx.allowEdit = mergedSettings.allowEdit;
          draftCtx.scrollPastEnd = mergedSettings.scrollPastEnd !== false;
          // hooks synced in a dedicated effect — avoid re-init on hooks identity churn
          draftCtx.hooks = hooksRef.current;
          // draftCtx.fontList = mergedSettings.fontList;
          // no sheets yet: a host may pass them later
          if (_.isEmpty(draftCtx.luckysheetfile)) return;
          if (_.isEmpty(draftCtx.currentSheetId)) {
            initSheetIndex(draftCtx);
          }
          let sheetIdx = getSheetIndex(draftCtx, draftCtx.currentSheetId);
          if (sheetIdx == null) {
            if ((draftCtx.luckysheetfile?.length ?? 0) > 0) {
              sheetIdx = 0;
              draftCtx.currentSheetId = draftCtx.luckysheetfile[0].id!;
            }
          }
          if (sheetIdx == null) return;

          const sheet = draftCtx.luckysheetfile?.[sheetIdx];
          if (!sheet) return;

          let { data } = sheet;
          // expand cell data
          if (_.isEmpty(data)) {
            const temp = initSheetData(draftCtx, sheet, sheetIdx);
            if (!_.isNull(temp)) {
              data = temp;
            }
            setFormulaCellInfoMap(draftCtx, sheet.calcChain, data);
          }

          if (
            _.isEmpty(draftCtx.luckysheet_select_save) &&
            !_.isEmpty(sheet.luckysheet_select_save)
          ) {
            draftCtx.luckysheet_select_save = selectionInside(
              sheet.luckysheet_select_save,
              data
            );
          }
          if (draftCtx.luckysheet_select_save?.length === 0) {
            if (
              data?.[0]?.[0]?.mc &&
              !_.isNil(data?.[0]?.[0]?.mc?.rs) &&
              !_.isNil(data?.[0]?.[0]?.mc?.cs)
            ) {
              draftCtx.luckysheet_select_save = [
                {
                  row: [0, data[0][0].mc.rs - 1],
                  column: [0, data[0][0].mc.cs - 1],
                },
              ];
            } else {
              draftCtx.luckysheet_select_save = [
                {
                  row: [0, 0],
                  column: [0, 0],
                },
              ];
            }
          }

          // with its active cell, which a saved selection may not name
          draftCtx.luckysheet_select_save = normalizeSelection(
            draftCtx,
            _.cloneDeep(draftCtx.luckysheet_select_save)
          );

          draftCtx.config = _.isNil(sheet.config) ? {} : sheet.config;
          draftCtx.insertedImgs = sheet.images;
          draftCtx.currency = mergedSettings.currency || "";

          draftCtx.zoomRatio = _.isNil(sheet.zoomRatio) ? 1 : sheet.zoomRatio;
          draftCtx.rowHeaderWidth =
            mergedSettings.rowHeaderWidth * draftCtx.zoomRatio;
          draftCtx.columnHeaderHeight =
            mergedSettings.columnHeaderHeight * draftCtx.zoomRatio;

          if (!_.isNil(sheet.defaultRowHeight)) {
            draftCtx.defaultrowlen = Number(sheet.defaultRowHeight);
          } else {
            draftCtx.defaultrowlen = mergedSettings.defaultRowHeight;
          }

          if (!_.isNil(sheet.addRows)) {
            draftCtx.addDefaultRows = Number(sheet.addRows);
          } else {
            draftCtx.addDefaultRows = mergedSettings.addRows;
          }

          if (!_.isNil(sheet.defaultColWidth)) {
            draftCtx.defaultcollen = Number(sheet.defaultColWidth);
          } else {
            draftCtx.defaultcollen = mergedSettings.defaultColWidth;
          }

          if (!_.isNil(sheet.showGridLines)) {
            const { showGridLines } = sheet;
            if (showGridLines === 0 || showGridLines === false) {
              draftCtx.showGridLines = false;
            } else {
              draftCtx.showGridLines = true;
            }
          } else {
            draftCtx.showGridLines = true;
          }
          if (_.isNil(mergedSettings.lang)) {
            const lang =
              (navigator.languages && navigator.languages[0]) ||
              navigator.language ||
              // @ts-ignore
              navigator.userLanguage;
            draftCtx.lang = lang;
          }
          // no currency set: the language's (Excel follows the locale)
          if (!mergedSettings.currency) {
            draftCtx.currency = defaultCurrencySymbol(draftCtx.lang);
          }
        },
        { noHistory: true }
      );
    }, [
      context.currentSheetId,
      context.luckysheetfile.length,
      originalData,
      mergedSettings.defaultRowHeight,
      mergedSettings.defaultColWidth,
      mergedSettings.column,
      mergedSettings.row,
      mergedSettings.defaultFontSize,
      mergedSettings.defaultFontFamily,
      mergedSettings.devicePixelRatio,
      mergedSettings.lang,
      mergedSettings.allowEdit,
      mergedSettings.generateSheetId,
      setContextWithProduce,
      initSheetData,
      mergedSettings.rowHeaderWidth,
      mergedSettings.columnHeaderHeight,
      mergedSettings.addRows,
      mergedSettings.currency,
      mergedSettings.scrollPastEnd,
    ]);

    // Sheets other than the one shown are expanded from celldata after the
    // first paint, one per idle slot, so opening a big multi-sheet workbook
    // does not wait for sheets nobody is looking at yet.
    const pendingSheets = context.luckysheetfile.reduce(
      (n, s) =>
        s.id !== context.currentSheetId && _.isEmpty(s.data) ? n + 1 : n,
      0
    );
    useEffect(() => {
      if (pendingSheets === 0) return undefined;
      return scheduleIdle(() => {
        setContextWithProduce(
          (draftCtx) => {
            const files = draftCtx.luckysheetfile;
            const idx = files.findIndex(
              (s) => s.id !== draftCtx.currentSheetId && _.isEmpty(s.data)
            );
            if (idx < 0) return;
            const sheet = files[idx];
            const data = initSheetData(draftCtx, sheet, idx);
            setFormulaCellInfoMap(draftCtx, sheet.calcChain, data ?? undefined);
          },
          { noHistory: true }
        );
      });
    }, [pendingSheets, initSheetData, setContextWithProduce]);

    // Colour theme: resolved here so the canvas (ctx.theme) and the CSS
    // tokens (data-theme on the root) always agree. Layout effect so the
    // first painted frame already uses the right palette.
    const resolvedTheme = useResolvedTheme(mergedSettings.theme);
    useLayoutEffect(() => {
      setContextWithProduce(
        (draftCtx) => {
          draftCtx.theme = resolvedTheme;
        },
        { noHistory: true }
      );
    }, [resolvedTheme, setContextWithProduce]);

    const onKeyDown = useCallback(
      (e: React.KeyboardEvent<HTMLDivElement>) => {
        const { nativeEvent } = e;
        // handling undo and redo ahead because handleUndo and handleRedo
        // themselves are calling setContext, and should not be nested
        // in setContextWithProduce. While a cell is being edited the editor
        // undoes its own typing, like Excel.
        const editing =
          context.luckysheetCellUpdate.length > 0 ||
          isOtherTextField(e.target, cellInput.current, fxInput.current);
        const letter = shortcutLetter(nativeEvent);
        if (!editing && (e.ctrlKey || e.metaKey) && letter === "z") {
          if (e.shiftKey) {
            redoByUser();
          } else {
            undoByUser();
          }
          e.stopPropagation();
          e.preventDefault();
          return;
        }
        if (!editing && (e.ctrlKey || e.metaKey) && letter === "y") {
          redoByUser();
          e.stopPropagation();
          e.preventDefault();
          return;
        }
        // Ctrl+- / Ctrl++ on whole rows/columns: run as a row/column op so
        // undo and collaboration see it
        const rowColOp = getRowColShortcutOp(
          context,
          nativeEvent,
          cellInput.current,
          fxInput.current
        );
        if (rowColOp) {
          e.preventDefault();
          e.stopPropagation();
          const steps = rowColShortcutSteps(context, rowColOp);
          let allowed = false;
          withUndoGroup(globalCache.current, () =>
            steps.forEach((step, i) =>
              setContextWithProduce((draftCtx) => {
                if (i === 0) allowed = canApplyRowColSteps(draftCtx, steps);
                if (allowed) applyRowColShortcutOp(draftCtx, step);
              }, step)
            )
          );
          return;
        }
        setContextWithProduce((draftCtx) => {
          handleGlobalKeyDown(
            draftCtx,
            cellInput.current!,
            fxInput.current!,
            nativeEvent,
            globalCache.current!,
            undoByUser, // still passing them here to satisfy API
            redoByUser,
            canvas.current!.getContext("2d")!
          );
        });
      },
      [context, redoByUser, undoByUser, setContextWithProduce]
    );

    const onPaste = useCallback(
      (e: ClipboardEvent) => {
        // deal with multi instance case, only the focused sheet handles the paste
        if (
          cellInput.current === document.activeElement ||
          (document.activeElement?.className === "fortune-sheet-overlay" &&
            workbookContainer.current?.contains(document.activeElement))
        ) {
          let { clipboardData } = e;
          if (!clipboardData) {
            // @ts-ignore
            // for IE
            clipboardData = window.clipboardData;
          }
          const html = clipboardData!.getData("text/html");
          const range = context.luckysheet_select_save;
          // a table pasted into the text of a cell stays text
          const table =
            range?.length === 1 &&
            selectionCache.isPasteAction &&
            isAllowEdit(context) &&
            context.luckysheetCellUpdate.length === 0 &&
            html.toLowerCase().includes("<table")
              ? new DOMParser()
                  .parseFromString(html, "text/html")
                  .querySelector("table")
              : null;
          let rowToBeAdded = 0;
          if (table) {
            const rows =
              context.luckysheetfile[
                getSheetIndex(
                  context,
                  context!.currentSheetId! as string
                ) as number
              ].data!.length;
            const [top] = range![0].row;
            const [left] = range![0].column;
            const width =
              _.max(
                _.map(table.rows, (row) => _.sumBy(row.cells, "colSpan"))
              ) || 1;
            // no rows for a table that may not be pasted
            if (
              isAllowEdit(context, [
                { row: [top, rows - 1], column: [left, left + width - 1] },
              ])
            )
              rowToBeAdded = table.rows.length + top - rows;
          }
          // growing the sheet and pasting are one undo step
          const endUndoGroup = beginUndoGroup(globalCache.current);
          let fits = true;
          if (rowToBeAdded > 0) {
            const insertRowColOp: SetContextOptions["insertRowColOp"] = {
              type: "row",
              index:
                context.luckysheetfile[
                  getSheetIndex(
                    context,
                    context!.currentSheetId! as string
                  ) as number
                ].data!.length - 1,
              count: rowToBeAdded,
              direction: "rightbottom",
              id: context.currentSheetId,
            };
            setContextWithProduce(
              (draftCtx) => {
                try {
                  insertRowCol(draftCtx, insertRowColOp);
                  draftCtx.luckysheet_select_save = range;
                } catch (err: any) {
                  fits = false;
                  const { rightclick } = locale(draftCtx);
                  draftCtx.warnDialog =
                    err.message === "readOnly"
                      ? rightclick.cannotInsertOnRowReadOnly
                      : rightclick.rowOverLimit;
                }
              },
              {
                insertRowColOp,
              }
            );
          }
          setContextWithProduce((draftCtx) => {
            if (!fits) {
              selectionCache.isPasteAction = false;
              return;
            }
            try {
              handlePaste(draftCtx, pastedText(e, clipboardData));
            } catch (err: any) {
              console.error(err);
            }
          });
          endUndoGroup();
        }
      },
      [context, setContextWithProduce]
    );

    // context menus (cell, header, filter, sheet tab, sheet list)
    const closePopovers = useCallback(() => {
      setContextWithProduce((draftCtx) => {
        draftCtx.contextMenu = {};
        draftCtx.filterContextMenu = undefined;
        draftCtx.showSheetList = undefined;
      });
    }, [setContextWithProduce]);

    useEffect(() => {
      document.addEventListener("paste", onPaste);
      return () => {
        document.removeEventListener("paste", onPaste);
      };
    }, [onPaste]);

    // expose APIs
    useImperativeHandle(
      ref,
      () =>
        generateAPIs(
          context,
          setContextWithProduce,
          handleUndo,
          handleRedo,
          mergedSettings,
          cellInput.current,
          scrollbarX.current,
          scrollbarY.current,
          flushRecalcNow,
          globalCache.current
        ),
      [
        context,
        setContextWithProduce,
        handleUndo,
        handleRedo,
        mergedSettings,
        flushRecalcNow,
      ]
    );

    // ~1300 lines of static SVG symbols: keep the element identity stable so
    // React skips it on every context change.
    const svgDefines = useMemo(
      () => <SVGDefines currency={context.currency ?? ""} />,
      [context.currency]
    );

    // Stable elements, each in its own TrackedScope: a Workbook render (on
    // every context change) skips them, and each re-renders only when the
    // context fields it reads change.

    const i = getSheetIndex(context, context.currentSheetId);
    if (i == null) {
      return null;
    }
    const sheet = context.luckysheetfile?.[i];
    if (!sheet) {
      return null;
    }

    return (
      <WorkbookProvider store={store} value={providerValue}>
        <ModalProvider>
          <SidePaneProvider>
            <div
              className="fortune-container"
              data-theme={resolvedTheme}
              data-chrome={
                mergedSettings.chrome === "compact" ? "compact" : "suite"
              }
              // a selected chart, shape, picture or slicer hides the cell
              // selection until it is deselected (Excel)
              data-object-selected={
                context.activeChart ||
                context.selectedCharts?.length ||
                context.activeShapes?.length ||
                context.activeImg ||
                context.activeSlicer
                  ? true
                  : undefined
              }
              data-chart-sheet={sheet.chartSheet ? true : undefined}
              ref={workbookContainer}
              onKeyDown={onKeyDown}
            >
              <section
                aria-labelledby="shortcuts-heading"
                id="shortcut-list"
                className="sr-only"
                tabIndex={0}
                aria-live="polite"
              >
                <h2 id="shortcuts-heading">{info.shortcuts}</h2>
                <ul>
                  <li>{info.toggleSheetFocusShortcut}</li>
                  <li>{info.selectRangeShortcut}</li>
                  <li>{info.autoFillDownShortcut}</li>
                  <li>{info.autoFillRightShortcut}</li>
                  <li>{info.boldTextShortcut}</li>
                  <li>{info.copyShortcut}</li>
                  <li>{info.pasteShortcut}</li>
                  <li>{info.undoShortcut}</li>
                  <li>{info.redoShortcut}</li>
                  <li>{info.deleteCellContentShortcut}</li>
                  <li>{info.confirmCellEditShortcut}</li>
                  <li>{info.moveRightShortcut}</li>
                  <li>{info.moveLeftShortcut}</li>
                </ul>
              </section>
              {svgDefines}
              {/*
              The suite shell (docs/DESIGN.md): ribbon pane, grid pane
              (formula bar + grid) with the side pane dock right of it, and
              the bottom pane (sheet tabs, status bar, zoom).
            */}
              {mergedSettings.showToolbar && (
                <div className="fortune-pane fortune-ribbon-pane">
                  <TrackedScope>{RIBBON}</TrackedScope>
                </div>
              )}
              <div className="fortune-body">
                <div className="fortune-pane fortune-grid-pane">
                  {mergedSettings.showFormulaBar && (
                    <TrackedScope>{FX_EDITOR}</TrackedScope>
                  )}
                  <Sheet sheet={sheet} />
                </div>
                <SidePaneSlot />
              </div>
              {(mergedSettings.showSheetTabs ||
                mergedSettings.showStatsBar) && (
                <div className="fortune-pane fortune-bottom-pane">
                  <div className="fortune-bottom-bar">
                    {mergedSettings.showSheetTabs && (
                      <TrackedScope>{SHEET_TAB}</TrackedScope>
                    )}
                    {mergedSettings.showStatsBar && (
                      <TrackedScope>{STATUS_BAR}</TrackedScope>
                    )}
                    <TrackedScope>{VIEW_CONTROLS}</TrackedScope>
                  </div>
                </div>
              )}
              <TrackedScope>{CONTEXT_MENU}</TrackedScope>
              <TrackedScope>{FILTER_MENU}</TrackedScope>
              <TrackedScope>{DATA_TOOLS_LAYER}</TrackedScope>
              <TrackedScope>{SHEET_TAB_CONTEXT_MENU}</TrackedScope>
              {context.formatCellsDialog && (
                <TrackedScope>{FORMAT_CELLS}</TrackedScope>
              )}
              {context.showSheetList && (
                <TrackedScope>{SHEET_LIST}</TrackedScope>
              )}
              {!_.isEmpty(context.contextMenu) && (
                <div
                  onMouseDown={closePopovers}
                  // scrolling the page under an open menu closes it
                  onWheel={closePopovers}
                  onMouseMove={(e) => e.stopPropagation()}
                  onMouseUp={(e) => e.stopPropagation()}
                  onContextMenu={(e) => {
                    e.preventDefault();
                    e.stopPropagation();
                  }}
                  className="fortune-popover-backdrop"
                />
              )}
            </div>
          </SidePaneProvider>
        </ModalProvider>
      </WorkbookProvider>
    );
  }
);

export default Workbook;
