import {
  addSheet,
  api,
  Cell,
  commitOpenEdit,
  Context,
  deleteRowCol,
  deleteSheet,
  editGroupedSheets,
  insertRowCol,
  Op,
  opToPatch,
  recalcAfterStructuralChange,
  removeEditingComment,
  Range,
  Selection,
  Presence,
  Settings,
  SingleRange,
  createFilterOptions,
  expandCellData,
  setFormulaCellInfoMap,
  getSheetIndex,
  Sheet,
  CellMatrix,
  CellWithRowAndCol,
  invalidateSpillAnchors,
  hasPendingRecalc,
  isValidFormatCode,
  isWorkbookStructureProtected,
  execFunctionGroup,
  groupValuesRefresh,
  syncContextAfterHistory,
  GlobalCache,
} from "@lofcz/tinysheet-core";
import { applyPatches } from "immer";
import _ from "lodash";
import { SetContextOptions } from "../../context";
import { selectionInside } from "./selection";
import { moveCommentDrafts } from "../ThreadedComments/useThreadedComments";
import {
  cellsAfter,
  commitBeforeHide,
  followRowColChange,
  leaveDeletedSheet,
} from "./remoteChange";

export function generateAPIs(
  context: Context,
  applyChange: (
    recipe: (ctx: Context) => void,
    options?: SetContextOptions
  ) => void,
  handleUndo: () => void,
  handleRedo: () => void,
  settings: Required<Settings>,
  cellInput: HTMLDivElement | null,
  scrollbarX: HTMLDivElement | null,
  scrollbarY: HTMLDivElement | null,
  flushRecalcNow?: () => Context,
  globalCache: GlobalCache = { undoList: [], redoList: [] }
) {
  // A queued (time-sliced) recalculation is finished first, so values read
  // through the API are final.
  const settled = () =>
    flushRecalcNow && hasPendingRecalc(context) ? flushRecalcNow() : context;
  // Recalculate only dependents of this mutation. The native engine queues
  // these changes in manual mode, preserving Excel's F9 behavior.
  const mutateValues = (
    ctx: Context,
    options: api.CommonOptions,
    range: SingleRange,
    mutate: () => void
  ) => {
    mutate();
    const sheet = api.getSheet(ctx, options);
    const cache = ctx.formulaCache;
    cache.execFunctionGlobalData = {};
    cache.execFunctionExist = [];
    for (let r = range.row[0]; r <= range.row[1]; r++)
      for (let c = range.column[0]; c <= range.column[1]; c++)
        cache.execFunctionExist.push({ r, c, id: sheet.id });
    execFunctionGroup(
      ctx,
      null as any,
      null as any,
      null,
      sheet.id,
      sheet.data
    );
    groupValuesRefresh(ctx);
    cache.execFunctionGlobalData = null;
  };
  // Validate before scheduling React's state recipe: throwing from a deferred
  // recipe escapes the API caller and unmounts the workbook's error boundary.
  // What only the recipe can tell (the sheet was deleted meanwhile, a cell
  // past its end) is found before it changes anything: it is reported and the
  // workbook stays as it is.
  const attempt = (change: () => void) => {
    try {
      change();
    } catch (e) {
      if (e !== api.SHEET_NOT_FOUND && e !== api.INVALID_PARAMS) throw e;
      console.error(e);
    }
  };
  const setContext: typeof applyChange = (recipe, options) =>
    applyChange((ctx) => {
      // a call names its sheet, and another editor's group is not this one
      editGroupedSheets(ctx);
      attempt(() => recipe(ctx));
    }, options);
  // Sheets not shown yet hold their cells as `celldata` until the browser is
  // idle (see the Workbook); a change needs the matrix now.
  const targetIndex = (ctx: Context, options: api.CommonOptions) =>
    options.index ?? getSheetIndex(ctx, options.id || ctx.currentSheetId);
  const expandPending = (
    ctx: Context,
    options: api.CommonOptions,
    mutable: boolean
  ) => {
    const index = targetIndex(ctx, options);
    const sheet = index == null ? undefined : ctx.luckysheetfile[index];
    if (!sheet || !_.isEmpty(sheet.data)) return;
    sheet.data = expandCellData(
      sheet,
      ctx.defaultrowNum,
      ctx.defaultcolumnNum,
      { mutable }
    );
    delete sheet.celldata;
    setFormulaCellInfoMap(ctx, sheet.calcChain, sheet.data);
  };
  const expandNow = (options: api.CommonOptions) => {
    const index = targetIndex(context, options);
    if (index == null || _.isEmpty(context.luckysheetfile[index]?.data)) {
      applyChange((ctx) => expandPending(ctx, options, false), {
        noHistory: true,
      });
    }
  };
  const changeSheetCells = (
    options: api.CommonOptions,
    recipe: (ctx: Context) => void
  ) => {
    expandNow(options);
    setContext(recipe);
  };
  // the context holds the default sizes of the shown sheet
  const withDefaultSizes = (): Context => ({
    ...context,
    defaultrowlen: settings.defaultRowHeight,
    defaultcollen: settings.defaultColWidth,
  });
  const validateCell = (row: number, column: number) => {
    if (!_.isNumber(row) || !_.isNumber(column))
      throw new Error("row or column cannot be null or undefined");
  };
  const validateValues = (data: any[][], range: SingleRange) => {
    if (data == null || !_.isPlainObject(range)) throw api.INVALID_PARAMS;
    if (
      data.length !== range.row[1] - range.row[0] + 1 ||
      data[0].length !== range.column[1] - range.column[0] + 1
    )
      throw new Error("data size does not match range");
  };
  const validateFormat = (attr: keyof Cell, value: any) => {
    if (
      attr === "ct" &&
      (!value ||
        typeof value.fa !== "string" ||
        value.t == null ||
        !isValidFormatCode(value.fa))
    )
      throw new Error(
        'Invalid Excel number format; quote currency literals, e.g. #,##0.00 "Kč".'
      );
  };
  type ApiCall = {
    name: string;
    args: any[];
  };

  const setCellValue = (
    ctx: Context,
    row: number,
    column: number,
    value: any,
    options: api.CommonOptions & { type?: keyof Cell } = {}
  ) =>
    mutateValues(
      ctx,
      options,
      { row: [row, row], column: [column, column] },
      () => api.setCellValue(ctx, row, column, value, cellInput, options)
    );
  const clearCell = (
    ctx: Context,
    row: number,
    column: number,
    options: api.CommonOptions = {}
  ) =>
    mutateValues(
      ctx,
      options,
      { row: [row, row], column: [column, column] },
      () => api.clearCell(ctx, row, column, options)
    );
  const setCellValuesByRange = (
    ctx: Context,
    data: any[][],
    range: SingleRange,
    options: api.CommonOptions = {}
  ) =>
    mutateValues(ctx, options, range, () =>
      api.setCellValuesByRange(ctx, data, range, cellInput, options)
    );
  // the entry in progress belongs to the sheet that was shown
  const activateSheet = (ctx: Context, options: api.CommonOptions = {}) => {
    if (api.getSheet(ctx, options).id !== ctx.currentSheetId)
      commitOpenEdit(ctx);
    api.activateSheet(ctx, options);
  };
  const newSheet = (ctx: Context, sheetId?: string, ...rest: any[]) => {
    // (a sheet added with an id is not shown)
    if (!sheetId) commitOpenEdit(ctx);
    api.addSheet(ctx, settings, sheetId, ...rest);
  };
  const removeSheet = (ctx: Context, options: api.CommonOptions = {}) => {
    if (!isWorkbookStructureProtected(ctx))
      leaveDeletedSheet(ctx, api.getSheet(ctx, options).id!);
    api.deleteSheet(ctx, options);
  };
  const targetOf = (args: any[]): api.CommonOptions | undefined =>
    _.findLast(
      args,
      (arg) => _.isPlainObject(arg) && ("id" in arg || "index" in arg)
    );
  // The core functions take a cell input before the options and settings
  // before the id of a new sheet; the methods do not. A batched call may pass
  // either list.
  const batched: Record<string, (ctx: Context, ...args: any[]) => void> = {
    setCellValue: (ctx, row, column, value, a, b) =>
      setCellValue(ctx, row, column, value, b ?? a ?? {}),
    clearCell,
    setCellValuesByRange: (ctx, data, range, a, b) =>
      setCellValuesByRange(ctx, data, range, b ?? a ?? {}),
    addSheet: (ctx, a, b, ...rest) =>
      _.isPlainObject(a)
        ? api.addSheet(ctx, a, b, ...rest)
        : newSheet(ctx, a ?? b, ...rest),
    activateSheet,
    deleteSheet: removeSheet,
  };
  const validateCall = ({ name, args }: ApiCall) => {
    if (["setCellValue", "clearCell", "setCellFormat"].includes(name))
      validateCell(args[0], args[1]);
    if (name === "setCellFormat") validateFormat(args[2], args[3]);
    if (name === "setCellFormatByRange") validateFormat(args[0], args[1]);
    if (name === "setCellValuesByRange") validateValues(args[0], args[1]);
  };
  return {
    applyOp: (ops: Op[]) => {
      // cells of a sheet not shown yet: the change needs its matrix
      _.uniq(
        ops
          .filter(
            ({ op, path }) =>
              path[0] === "data" ||
              op === "insertRowCol" ||
              op === "deleteRowCol"
          )
          .map(({ id }) => id)
      ).forEach((id) => {
        if (id) expandNow({ id });
      });
      const after = cellsAfter(context, ops);
      if (after) {
        moveCommentDrafts(globalCache, after);
        // the note being written belongs to the cell as it is now; an entry
        // of this editor, for the others as well
        if (context.editingCommentBox)
          setContext((ctx) => removeEditingComment(ctx, globalCache));
      }
      if (ops.some(({ path }) => path[0] === "hide"))
        setContext((ctx) => commitBeforeHide(ctx, ops));
      setContext(
        (ctx_) => {
          const [opPatches, specialOps] = opToPatch(ctx_, ops);
          let patches = opPatches;
          if (specialOps.length > 0) {
            // the change was made where it was allowed
            const { allowEdit } = ctx_;
            ctx_.allowEdit = true;
            const locked = ctx_.luckysheetfile.find(
              (sheet) => sheet.workbookProtection
            );
            const workbookProtection = locked?.workbookProtection;
            if (locked) delete locked.workbookProtection;
            const [specialOp] = specialOps;
            if (specialOp.op === "insertRowCol") {
              followRowColChange(ctx_, globalCache, specialOp, () => {
                try {
                  insertRowCol(ctx_, specialOp.value, false, true);
                } catch (e: any) {
                  console.error(e);
                }
              });
            } else if (specialOp.op === "deleteRowCol") {
              followRowColChange(ctx_, globalCache, specialOp, () =>
                deleteRowCol(ctx_, specialOp.value, true)
              );
            } else if (specialOp.op === "addSheet") {
              const name = opPatches.filter(
                (path) => path.path[0] === "name"
              )?.[0]?.value;
              const added: Sheet = { ...specialOp.value };
              // a copied sheet comes with its cells as a matrix; addSheet
              // takes them as `celldata`
              if (!added.celldata && added.data) {
                added.row = added.data.length;
                added.column = added.data[0]?.length;
                added.celldata = api.dataToCelldata(added.data);
              }
              if (added.id) {
                addSheet(ctx_, settings, added.id, false, name, added);
              }

              const fileIndex = getSheetIndex(ctx_, added.id!) as number;
              const cells = api.initSheetData(ctx_, fileIndex, added);
              setFormulaCellInfoMap(ctx_, added.calcChain, cells ?? undefined);
            } else if (specialOp.op === "deleteSheet") {
              leaveDeletedSheet(ctx_, specialOp.value.id);
              deleteSheet(ctx_, specialOp.value.id);
              patches = [];
            }
            ctx_.allowEdit = allowEdit;
            if (locked) locked.workbookProtection = workbookProtection;
          }
          // ops of a sheet that is not (or no longer) here have no place
          patches = patches.filter(
            ({ path }) =>
              path[0] === "luckysheetfile" || path[0] === "insertedImgs"
          );
          if (ops[0]?.path?.[0] === "filter_select") {
            if (ops[0].id === ctx_.currentSheetId)
              ctx_.luckysheet_filter_save = ops[0].value;
          } else if (ops[0]?.path?.[0] === "hide") {
            //  hide sheet
            if (ctx_.currentSheetId === ops[0].id) {
              const shownSheets = ctx_.luckysheetfile.filter(
                (sheet) =>
                  (_.isUndefined(sheet.hide) || sheet?.hide !== 1) &&
                  sheet.id !== ops[0].id
              );
              const next = _.sortBy(shownSheets, (sheet) => sheet.order)[0];
              // two users may each hide one of the last two sheets
              if (next) ctx_.currentSheetId = next.id as string;
            }
          }
          createFilterOptions(ctx_, ctx_.luckysheet_filter_save, ops[0]?.id);
          if (patches.length === 0) return;

          // Filter out patches that would fail due to null/undefined intermediate paths
          const validPatches = patches.filter((patch) => {
            try {
              if (patch.path.length < 2) return true;

              let current: any = ctx_;
              // Check all intermediate paths except the last one
              for (let i = 0; i < patch.path.length - 1; i += 1) {
                const key = patch.path[i];
                if (current[key] === null || current[key] === undefined) {
                  // For "add" operations, we might need to create the path
                  if (patch.op === "add") {
                    // Initialize missing intermediate objects/arrays
                    const nextKey = patch.path[i + 1];
                    current[key] = typeof nextKey === "number" ? [] : {};
                  } else {
                    console.warn(
                      "Skipping patch due to null/undefined path:",
                      patch
                    );
                    return false;
                  }
                }
                current = current[key];
              }
              return true;
            } catch (e) {
              console.warn("Skipping invalid patch:", patch, e);
              return false;
            }
          });

          if (validPatches.length === 0) return;

          try {
            applyPatches(ctx_, validPatches);
            syncContextAfterHistory(ctx_, validPatches);
            // the formulas were calculated without the cells of the patches
            if (after) recalcAfterStructuralChange(ctx_);
            // cells may now hold spill anchors the anchor index does not know
            invalidateSpillAnchors(ctx_);
          } catch (e) {
            console.error(e);
          }
        },
        { noHistory: true }
      );
    },

    getCellValue: (
      row: number,
      column: number,
      options: api.CommonOptions & { type?: keyof Cell } = {}
    ) => api.getCellValue(settled(), row, column, options),

    /**
     * Finish a queued (time-sliced) recalculation now, so every formula cell
     * holds its final value.
     */
    flushRecalc: () => {
      settled();
    },

    setCellValue: (
      row: number,
      column: number,
      value: any,
      options: api.CommonOptions & { type?: keyof Cell } = {}
    ) => {
      validateCell(row, column);
      changeSheetCells(options, (draftCtx) =>
        setCellValue(draftCtx, row, column, value, options)
      );
    },

    clearCell: (
      row: number,
      column: number,
      options: api.CommonOptions = {}
    ) => {
      validateCell(row, column);
      changeSheetCells(options, (draftCtx) =>
        clearCell(draftCtx, row, column, options)
      );
    },

    setCellFormat: (
      row: number,
      column: number,
      attr: keyof Cell,
      value: any,
      options: api.CommonOptions = {}
    ) => {
      validateCell(row, column);
      validateFormat(attr, value);
      changeSheetCells(options, (draftCtx) =>
        api.setCellFormat(draftCtx, row, column, attr, value, options)
      );
    },

    autoFillCell: (
      copyRange: SingleRange,
      applyRange: SingleRange,
      direction: "up" | "down" | "left" | "right"
    ) =>
      setContext((draftCtx) =>
        api.autoFillCell(draftCtx, copyRange, applyRange, direction)
      ),

    freeze: (
      type: "row" | "column" | "both",
      range: { row: number; column: number },
      options: api.CommonOptions = {}
    ) => setContext((draftCtx) => api.freeze(draftCtx, type, range, options)),

    insertRowOrColumn: (
      type: "row" | "column",
      index: number,
      count: number,
      direction: "lefttop" | "rightbottom" = "rightbottom",
      options: api.CommonOptions = {}
    ) =>
      changeSheetCells(options, (draftCtx) =>
        api.insertRowOrColumn(draftCtx, type, index, count, direction, options)
      ),

    deleteRowOrColumn: (
      type: "row" | "column",
      start: number,
      end: number,
      options: api.CommonOptions = {}
    ) =>
      changeSheetCells(options, (draftCtx) =>
        api.deleteRowOrColumn(draftCtx, type, start, end, options)
      ),

    hideRowOrColumn: (rowOrColInfo: string[], type: "row" | "column") =>
      setContext((draftCtx) =>
        api.hideRowOrColumn(draftCtx, rowOrColInfo, type)
      ),

    showRowOrColumn: (rowOrColInfo: string[], type: "row" | "column") =>
      setContext((draftCtx) =>
        api.showRowOrColumn(draftCtx, rowOrColInfo, type)
      ),

    setRowHeight: (
      rowInfo: Record<string, number>,
      options: api.CommonOptions = {},
      custom: boolean = false
    ) =>
      setContext((draftCtx) =>
        api.setRowHeight(draftCtx, rowInfo, options, custom)
      ),

    setColumnWidth: (
      columnInfo: Record<string, number>,
      options: api.CommonOptions = {},
      custom: boolean = false
    ) =>
      setContext((draftCtx) =>
        api.setColumnWidth(draftCtx, columnInfo, options, custom)
      ),

    getRowHeight: (rows: number[], options: api.CommonOptions = {}) =>
      api.getRowHeight(withDefaultSizes(), rows, options),

    getColumnWidth: (columns: number[], options: api.CommonOptions = {}) =>
      api.getColumnWidth(withDefaultSizes(), columns, options),

    getSelection: () => api.getSelection(context),

    getFlattenRange: (range: Range) => api.getFlattenRange(context, range),

    getCellsByFlattenRange: (range?: { r: number; c: number }[]) =>
      api.getCellsByFlattenRange(context, range),

    getSelectionCoordinates: () => api.getSelectionCoordinates(context),

    getCellsByRange: (range: Selection, options: api.CommonOptions = {}) =>
      api.getCellsByRange(context, range, options),

    getHtmlByRange: (range: Range, options: api.CommonOptions = {}) =>
      api.getHtmlByRange(context, range, options),

    setSelection: (range: Range, options: api.CommonOptions = {}) =>
      changeSheetCells(options, (draftCtx) => {
        const { data } = api.getSheet(draftCtx, options);
        const inside = selectionInside(range, data);
        if (inside.length === 0 && range.length > 0) throw api.INVALID_PARAMS;
        api.setSelection(draftCtx, inside, options);
      }),

    setCellValuesByRange: (
      data: any[][],
      range: SingleRange,
      options: api.CommonOptions = {}
    ) => {
      validateValues(data, range);
      changeSheetCells(options, (draftCtx) =>
        setCellValuesByRange(draftCtx, data, range, options)
      );
    },

    setCellFormatByRange: (
      attr: keyof Cell,
      value: any,
      range: Range | SingleRange,
      options: api.CommonOptions = {}
    ) => {
      validateFormat(attr, value);
      changeSheetCells(options, (draftCtx) =>
        api.setCellFormatByRange(draftCtx, attr, value, range, options)
      );
    },

    mergeCells: (
      ranges: Range,
      type: string,
      options: api.CommonOptions = {}
    ) =>
      changeSheetCells(options, (draftCtx) =>
        api.mergeCells(draftCtx, ranges, type, options)
      ),

    cancelMerge: (ranges: Range, options: api.CommonOptions = {}) =>
      changeSheetCells(options, (draftCtx) =>
        api.cancelMerge(draftCtx, ranges, options)
      ),

    getAllSheets: () => api.getAllSheets(context),
    getWorkbookMetadata: () => structuredClone(context.workbookMetadata ?? {}),

    getSheet: (options: api.CommonOptions = {}) =>
      api.getSheetWithLatestCelldata(context, options),

    addSheet: (sheetId?: string) => {
      const existingSheetIds = api
        .getAllSheets(context)
        .map((sheet) => sheet.id || "");
      if (sheetId && existingSheetIds.includes(sheetId)) {
        console.error(
          `Failed to add new sheet: A sheet with the id "${sheetId}" already exists. Please use a unique sheet id.`
        );
      } else {
        setContext((draftCtx) => newSheet(draftCtx, sheetId));
      }
    },

    deleteSheet: (options: api.CommonOptions = {}) =>
      setContext((draftCtx) => removeSheet(draftCtx, options)),

    updateSheet: (data: Sheet[]) =>
      setContext((draftCtx) => api.updateSheet(draftCtx, data)),

    activateSheet: (options: api.CommonOptions = {}) =>
      setContext((draftCtx) => activateSheet(draftCtx, options)),

    setSheetName: (name: string, options: api.CommonOptions = {}) =>
      setContext((draftCtx) => api.setSheetName(draftCtx, name, options)),

    setSheetOrder: (orderList: Record<string, number>) =>
      setContext((draftCtx) => api.setSheetOrder(draftCtx, orderList)),

    scroll: (options: {
      scrollLeft?: number;
      scrollTop?: number;
      targetRow?: number;
      targetColumn?: number;
    }) => api.scroll(context, scrollbarX, scrollbarY, options),

    addPresences: (newPresences: Presence[]) => {
      setContext((draftCtx) => {
        draftCtx.presences = _.differenceBy(
          draftCtx.presences || [],
          newPresences,
          (v) => (v.userId == null ? v.username : v.userId)
        ).concat(newPresences);
      });
    },

    removePresences: (
      arr: {
        username: string;
        userId?: string;
      }[]
    ) => {
      setContext((draftCtx) => {
        if (draftCtx.presences != null) {
          draftCtx.presences = _.differenceBy(draftCtx.presences, arr, (v) =>
            v.userId == null ? v.username : v.userId
          );
        }
      });
    },

    handleUndo,
    handleRedo,

    calculateFormula: (id?: string, range?: SingleRange) => {
      setContext((draftCtx) => {
        api.calculateFormula(draftCtx, id, range);
      });
    },

    /**
     * Run an arbitrary mutation against the live workbook draft.
     * Used by @lofcz/tinysheet-excel applyExcelImport for
     * sizes + formula calc + chart refresh in one produce.
     */
    setContext: (
      recipe: (ctx: Context) => void,
      options?: SetContextOptions
    ) => {
      applyChange(recipe, options);
    },

    dataToCelldata: (data: CellMatrix | undefined) => {
      return api.dataToCelldata(data);
    },

    celldataToData: (
      celldata: CellWithRowAndCol[],
      rowCount?: number,
      colCount?: number
    ) => {
      return api.celldataToData(celldata, rowCount, colCount);
    },

    batchCallApis: (apiCalls: ApiCall[]) => {
      apiCalls.forEach(validateCall);
      apiCalls.forEach(({ args }) => {
        const target = targetOf(args);
        if (target) expandNow(target);
      });
      setContext((draftCtx) => {
        apiCalls.forEach((apiCall) => {
          const { name, args } = apiCall;
          const target = targetOf(args);
          expandPending(draftCtx, target ?? {}, true);
          const call = batched[name] ?? (api as any)[name];
          if (typeof call === "function") {
            attempt(() => call(draftCtx, ...args));
          } else {
            console.warn(`API ${name} does not exist`);
          }
        });
      });
    },
  };
}
