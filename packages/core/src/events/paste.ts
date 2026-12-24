import { noteEntries } from "../modules/groupEntries";
import _ from "lodash";
import { checkProtection } from "../modules/protection";
import { Context, getFlowdata } from "../context";
import { setCellValue } from "../modules/cell";
import { locale } from "../locale";
import { delFunctionGroup, execfunction } from "../modules/formula";
import { update } from "../modules/format";
import { resolveTypedInput } from "../modules/inputParse";
import { activeCellRange } from "../modules/navigation";
import { selectionCache } from "../modules/selection";
import { Cell } from "../types";
import { getSheetIndex, isAllowEdit } from "../utils";
import { endCopiedRange } from "../modules/copiedRange";
import { checkEditGuards } from "../modules/extensions";
import { MAX_COLUMNS, MAX_ROWS } from "../modules/refAdjust";
import { expandRowsAndColumns } from "../modules/sheet";
import { jfrefreshgrid } from "../modules/refresh";
import { reconcileSpills } from "../modules/spill";
import {
  clipboardState,
  getClipboardToken,
  getCopySource,
  parseClipboardHtml,
  parseTsvFields,
  ParsedClipboard,
} from "../modules/clipboard";
import {
  liveSheetConfig,
  moveCellRange,
  rangeCutsMerge,
  stripBorders,
} from "../modules/moveCells";
import {
  getPasteTarget,
  pasteSpecial,
  PasteSpecialOptions,
} from "../modules/pasteSpecial";

type Rect = { row: [number, number]; column: [number, number] };

/** Top-left cell of the paste target (the active selection). */
function pasteAnchor(ctx: Context) {
  const sel = ctx.luckysheet_select_save;
  if (!sel || sel.length !== 1) return null;
  return { r: sel[0].row[0], c: sel[0].column[0] };
}

/** Whether every cell a paste reaches exists and can be edited. */
function canPasteInto(
  ctx: Context,
  target: { row: number[]; column: number[] }
) {
  if (target.row[1] >= MAX_ROWS || target.column[1] >= MAX_COLUMNS) {
    return false;
  }
  if (!checkProtection(ctx, "editCells", [target])) return false;
  if (!isAllowEdit(ctx, [target])) return false;
  // a paste replaces what it covers, like clearing does
  const refused = checkEditGuards(ctx, [target], "clear");
  if (refused) ctx.warnDialog = refused;
  return !refused;
}

/**
 * The cells a foreign block of `h` x `w` cells fills. A single cell goes
 * into a selected merged cell as a whole, which stays merged (Excel).
 */
function foreignTarget(ctx: Context, h: number, w: number) {
  const anchor = pasteAnchor(ctx);
  if (!anchor) return null;
  const { r, c } = anchor;
  const target: Rect = { row: [r, r + h - 1], column: [c, c + w - 1] };
  const { merge } = liveSheetConfig(ctx, ctx.currentSheetId);
  const merged = h === 1 && w === 1 ? merge?.[`${r}_${c}`] : undefined;
  if (merged) {
    const { rs, cs } = merged;
    return {
      target,
      merged,
      selection: { row: [r, r + rs - 1], column: [c, c + cs - 1] } as Rect,
    };
  }
  if (rangeCutsMerge(merge || {}, target)) return null;
  return { target, merged, selection: target };
}

function selectPasted(ctx: Context, rect: Rect) {
  const last = ctx.luckysheet_select_save?.[0];
  if (!last) return;
  last.row = [rect.row[0], rect.row[1]];
  last.column = [rect.column[0], rect.column[1]];
}

/**
 * Cut + paste: move the cut cells to the selection (Excel semantics: the
 * moved formulas keep their text and every reference to the moved cells, on
 * any sheet, follows them). See moveCellRange. Returns false when the move
 * was refused.
 */
function pasteHandlerOfCutPaste(
  ctx: Context,
  copyRange: Context["luckysheet_copy_save"]
) {
  if (!isAllowEdit(ctx) || !copyRange) return false;
  const anchor = pasteAnchor(ctx);
  if (!anchor || copyRange.copyRange.length !== 1) return false;
  const [src] = copyRange.copyRange;
  const range: Rect = {
    row: [src.row[0], src.row[1]],
    column: [src.column[0], src.column[1]],
  };
  const dest: Rect = {
    row: [anchor.r, anchor.r + range.row[1] - range.row[0]],
    column: [anchor.c, anchor.c + range.column[1] - range.column[0]],
  };
  const sameSheet = copyRange.dataSheetId === ctx.currentSheetId;
  // back in its place: nothing moves
  if (!sameSheet || !_.isEqual(range, dest)) {
    const refused = checkEditGuards(ctx, [dest], "edit");
    if (refused) {
      ctx.warnDialog = refused;
      return false;
    }
    try {
      const moved = moveCellRange(
        ctx,
        { sheetId: copyRange.dataSheetId, range },
        { sheetId: ctx.currentSheetId, row: anchor.r, column: anchor.c }
      );
      if (moved === false) return false;
    } catch (e) {
      // the source or the target would cut a merged area
      return false;
    }
  }
  selectPasted(ctx, dest);
  return true;
}

/** Paste our own copy (formulas with adjusted references). */
function pasteHandlerOfCopyPaste(
  ctx: Context,
  copyRange: Context["luckysheet_copy_save"],
  options: PasteSpecialOptions = {}
) {
  if (!isAllowEdit(ctx) || !copyRange) return false;
  const setsWidths =
    options.paste === "columnWidths" ||
    options.paste === "allUsingSourceColumnWidths";
  if (setsWidths && !checkProtection(ctx, "formatColumns")) return false;
  const target = getPasteTarget(ctx, options);
  if (!target || !canPasteInto(ctx, target)) return false;
  return pasteSpecial(ctx, options);
}

/**
 * Paste cells parsed from foreign HTML (Excel, Google Sheets, ...): values,
 * formats, merges and borders replace the target block.
 */
function pasteHandler(ctx: Context, parsed: ParsedClipboard) {
  if (!isAllowEdit(ctx)) return;
  const { cells, borders } = parsed;
  const h = cells.length;
  const w = cells[0]?.length ?? 0;
  if (h === 0 || w === 0) return;
  const d = getFlowdata(ctx);
  if (!d) return;
  const place = foreignTarget(ctx, h, w);
  if (!place) return;
  const { target, merged, selection } = place;
  // the pasted block may reach cells beyond the selection
  if (!canPasteInto(ctx, target)) return;
  const cfg = liveSheetConfig(ctx, ctx.currentSheetId);
  const anchor = { r: target.row[0], c: target.column[0] };

  const addr = target.row[1] - d.length + 1;
  const addc = target.column[1] - (d[0]?.length ?? 0) + 1;
  if (addr > 0 || addc > 0) {
    expandRowsAndColumns(d, Math.max(addr, 0), Math.max(addc, 0));
  }

  _.forEach(cfg.merge, (mc, key) => {
    if (
      !merged &&
      mc.r >= target.row[0] &&
      mc.r <= target.row[1] &&
      mc.c >= target.column[0] &&
      mc.c <= target.column[1]
    ) {
      delete cfg.merge![key];
    }
  });
  cfg.borderInfo = stripBorders(cfg.borderInfo, target);
  const file = ctx.luckysheetfile[getSheetIndex(ctx, ctx.currentSheetId)!];

  for (let i = 0; i < h; i += 1) {
    for (let j = 0; j < w; j += 1) {
      const R = anchor.r + i;
      const C = anchor.c + j;
      const old = d[R][C];
      // a link goes with the content it belonged to
      if (file.hyperlink) delete file.hyperlink[`${R}_${C}`];
      if (old?.f) delFunctionGroup(ctx, R, C, ctx.currentSheetId);
      const src = cells[i][j];
      let cell: Cell | null = src ? _.cloneDeep(src) : null;
      // a note belongs to its cell
      if (old?.ps) cell = { ...cell, ps: old.ps };
      if (merged) cell = { ...cell, mc: { ...merged } };
      else if (cell?.mc) {
        cell.mc = {
          ...cell.mc,
          r: cell.mc.r + anchor.r,
          c: cell.mc.c + anchor.c,
        };
        if (cell.mc.rs != null) {
          if (!cfg.merge) cfg.merge = {};
          cfg.merge[`${cell.mc.r}_${cell.mc.c}`] = {
            r: cell.mc.r,
            c: cell.mc.c,
            rs: cell.mc.rs,
            cs: cell.mc.cs ?? 1,
          };
        }
      }
      d[R][C] = cell;
      const bd = borders[`${i}_${j}`];
      if (bd && (bd.l || bd.r || bd.t || bd.b)) {
        if (!cfg.borderInfo) cfg.borderInfo = [];
        cfg.borderInfo.push({
          rangeType: "cell",
          value: {
            row_index: R,
            col_index: C,
            l: bd.l,
            r: bd.r,
            t: bd.t,
            b: bd.b,
          },
        });
      }
    }
  }

  file.config = cfg;
  ctx.config = cfg;
  selectPasted(ctx, selection);
  noteEntries(ctx, target);
  jfrefreshgrid(ctx, null, [target]);
  reconcileSpills(ctx, ctx.currentSheetId, { pasted: [target] });
}

/**
 * Paste plain text (TSV): every field is typed into its cell like Excel
 * does: numbers, dates, percentages and booleans are recognised, a leading
 * `=` makes a formula, and the target cells keep their formatting (a Text
 * formatted cell keeps the text as is). `rows` need not be equally long: the
 * block is as wide as the longest one, and cells without a field are emptied.
 */
function pasteTextHandler(ctx: Context, rows: string[][]) {
  if (!isAllowEdit(ctx)) return;
  const d = getFlowdata(ctx);
  const at = pasteAnchor(ctx);
  if (rows.length === 0 || !d || !at) return;
  // empty fields at the end add no rows and columns to the sheet
  const gridRows = d.length;
  const gridColumns = d[0]?.length ?? 0;
  const lastRow = _.findLastIndex(rows, (row) => row.some((v) => v !== ""));
  const widest = (width: (row: string[]) => number) =>
    rows.reduce((w, row) => Math.max(w, width(row)), 0);
  const h = Math.max(lastRow + 1, Math.min(rows.length, gridRows - at.r));
  const w = Math.max(
    widest((row) => _.findLastIndex(row, (v) => v !== "") + 1),
    Math.min(
      widest((row) => row.length),
      gridColumns - at.c
    )
  );
  if (h < 1 || w < 1) return;
  const place = foreignTarget(ctx, h, w);
  if (!place) return;
  const { target, selection } = place;
  // the pasted block may reach cells beyond the selection
  if (!canPasteInto(ctx, target)) return;
  const anchor = { r: target.row[0], c: target.column[0] };

  const addr = target.row[1] - d.length + 1;
  const addc = target.column[1] - (d[0]?.length ?? 0) + 1;
  if (addr > 0 || addc > 0) {
    expandRowsAndColumns(d, Math.max(addr, 0), Math.max(addc, 0));
  }

  const formulas: { r: number; c: number }[] = [];
  for (let i = 0; i < h; i += 1) {
    const R = anchor.r + i;
    const line = d[R];
    const fields = Math.min(rows[i].length, w);
    // in new rows and columns there is nothing to empty
    const end = R < gridRows ? Math.min(w, gridColumns - anchor.c) : 0;
    for (let j = 0; j < Math.max(fields, end); j += 1) {
      const C = anchor.c + j;
      const raw = rows[i][j] ?? "";
      const old = line[C];
      if (raw === "" && !old) continue;
      // merged cells stay merged: what they cover would be out of sight
      if (old?.mc && (old.mc.r !== R || old.mc.c !== C)) continue;
      if (old?.f) delFunctionGroup(ctx, R, C, ctx.currentSheetId);
      const cell: Cell = old ? _.cloneDeep(old) : {};
      delete cell.v;
      delete cell.m;
      delete cell.f;
      delete cell.qp;
      delete cell.img;
      delete (cell as any).spill;
      delete (cell as any).spillFrom;
      if (cell.ct?.t === "inlineStr") cell.ct = { fa: "General", t: "g" };

      const fa = cell.ct?.fa;
      if (raw.length > 1 && raw[0] === "=" && fa !== "@") {
        cell.f = raw;
        // entered: a General cell takes the format the formula gives
        if (fa === "General") delete cell.ct;
        formulas.push({ r: R, c: C });
      } else if (raw !== "") {
        let text = raw;
        let forceText = fa === "@";
        if (text[0] === "'") {
          text = text.slice(1);
          forceText = true;
        }
        if (forceText) {
          cell.v = text;
          cell.m = text;
          cell.ct = { ...(cell.ct || {}), fa: fa ?? "General", t: "s" };
          if (raw[0] === "'") cell.qp = 1;
        } else {
          const typed = resolveTypedInput(text, fa);
          cell.v = typed.v;
          cell.ct = { ...(cell.ct || {}), fa: typed.fa, t: typed.t };
          if (typeof typed.v === "number") cell.m = update(typed.fa, typed.v);
          else if (typeof typed.v === "boolean") {
            cell.m = typed.v ? "TRUE" : "FALSE";
          } else cell.m = String(typed.v);
          if (typeof typed.v === "string" && typed.v.indexOf("\n") >= 0) {
            cell.tb = "2";
          }
        }
      }
      line[C] = _.isEmpty(cell) ? null : cell;
    }
  }

  formulas.forEach(({ r, c }) => {
    const [, v, f] = execfunction(
      ctx,
      d[r][c]!.f!,
      r,
      c,
      undefined,
      undefined,
      true
    );
    setCellValue(ctx, r, c, d, { v, f });
  });

  selectPasted(ctx, selection);
  noteEntries(ctx, target);
  jfrefreshgrid(ctx, null, [target]);
  reconcileSpills(ctx, ctx.currentSheetId, { pasted: [target] });
}

/** Whether the copied range is what this page wrote to the clipboard last. */
function isLastCopy(ctx: Context) {
  return (
    !!ctx.luckysheet_copy_save?.copyRange?.length &&
    !!clipboardState.token &&
    getCopySource(ctx)?.token === clipboardState.token
  );
}

/** Whether the clipboard holds the copied range. */
function isOwnCopy(ctx: Context, html: string, text: string) {
  if (!isLastCopy(ctx)) return false;
  const token = getClipboardToken(html);
  if (token) return token === clipboardState.token;
  // plain text only (e.g. the context menu reads text): compare with what
  // the last copy wrote
  return !!text && text === clipboardState.text;
}

/** Whether this page holds a copy (or an unpasted cut) to paste. */
function hasPendingOwnCopy(ctx: Context) {
  return (
    isLastCopy(ctx) && clipboardState.token !== clipboardState.consumedCutToken
  );
}

function pasteOwnCopy(ctx: Context) {
  if (!ctx.luckysheet_paste_iscut) {
    return pasteHandlerOfCopyPaste(ctx, ctx.luckysheet_copy_save);
  }
  if (!pasteHandlerOfCutPaste(ctx, ctx.luckysheet_copy_save)) return false;
  // a cut is pasted only once (Excel)
  endCopiedRange(ctx);
  return true;
}

/**
 * Paste clipboard content: our own copy (formulas adjusted, cut = move),
 * then foreign HTML tables, then plain text (TSV).
 */
export function pasteClipboardContent(
  ctx: Context,
  html: string,
  text: string,
  _files?: FileList | File[]
) {
  if (isOwnCopy(ctx, html, text)) {
    pasteOwnCopy(ctx);
    return;
  }
  const token = getClipboardToken(html);
  if (token && token === clipboardState.consumedCutToken) return;
  if (html && html.indexOf("fortune-copy-action-image") > -1) return;

  if (html && html.toLowerCase().indexOf("<table") > -1) {
    const parsed = parseClipboardHtml(html, {
      fontjson: locale(ctx).fontjson as Record<string, number>,
    });
    if (parsed) {
      ctx.luckysheet_selection_range = [];
      pasteHandler(ctx, parsed);
      return;
    }
  }
  // (a picture copied together with text, as Word does, is left out; one copied
  // alone is no text)
  if (text) pasteTextHandler(ctx, parseTsvFields(text));
}

export function handlePaste(ctx: Context, e: ClipboardEvent) {
  // text pasted into an entry needs its own cell only
  const range =
    ctx.luckysheetCellUpdate.length > 0 && !selectionCache.isPasteAction
      ? activeCellRange(ctx)
      : undefined;
  if (!checkProtection(ctx, "editCells", range) || !isAllowEdit(ctx, range)) {
    selectionCache.isPasteAction = false;
    return;
  }

  if (selectionCache.isPasteAction) {
    ctx.luckysheetCellUpdate = [];
    selectionCache.isPasteAction = false;

    let { clipboardData } = e;
    if (!clipboardData) {
      // @ts-ignore
      // for IE
      clipboardData = window.clipboardData;
    }
    if (!clipboardData) return;

    const html = clipboardData.getData("text/html") || "";
    const text = clipboardData.getData("text/plain") || "";
    const txtdata = html || text;

    if (
      ctx.hooks.beforePaste?.(ctx.luckysheet_select_save, txtdata) === false
    ) {
      return;
    }
    pasteClipboardContent(ctx, html, text, clipboardData.files);
  } else if (ctx.luckysheetCellUpdate.length > 0) {
    // editing a cell: paste plain text only
    e.preventDefault();

    let { clipboardData } = e;
    if (!clipboardData) {
      // for IE
      // @ts-ignore
      clipboardData = window.clipboardData;
    }
    const text = clipboardData?.getData("text/plain");
    if (text) {
      document.execCommand("insertText", false, text);
    }
  }
}

/**
 * Paste from the context menu, where only the plain text of the clipboard
 * can be read (navigator.clipboard.readText, or the session fallback).
 */
export function handlePasteByClick(
  ctx: Context,
  clipboardData: string,
  triggerType?: string
) {
  if (!checkProtection(ctx, "editCells")) return;
  const allowEdit = isAllowEdit(ctx);
  if (!allowEdit) return;

  if (
    ctx.hooks.beforePaste?.(ctx.luckysheet_select_save, clipboardData) === false
  ) {
    return;
  }

  if (isOwnCopy(ctx, "", clipboardData)) {
    pasteOwnCopy(ctx);
  } else if (!clipboardData && hasPendingOwnCopy(ctx)) {
    // the system clipboard couldn't be read (permission denied, no API):
    // paste this page's last copy, like the old in-page clipboard did
    pasteOwnCopy(ctx);
  } else if (triggerType !== "btn" && clipboardData) {
    pasteTextHandler(ctx, parseTsvFields(clipboardData));
  }
}

/** Whether there is a range to paste from (the Format Painter leaves none). */
function hasCopiedRange(ctx: Context) {
  const save = ctx.luckysheet_copy_save;
  return (
    !!save?.copyRange?.length && getSheetIndex(ctx, save.dataSheetId) != null
  );
}

/**
 * Paste Special from the internal clipboard (the last copy of this page).
 * Returns false when there is no copied range to paste from.
 */
export function handlePasteSpecial(ctx: Context, options: PasteSpecialOptions) {
  if (!checkProtection(ctx, "editCells")) return false;
  if (!isAllowEdit(ctx)) return false;
  if (!hasCopiedRange(ctx)) return false;
  // Excel offers only a plain paste for a cut
  if (ctx.luckysheet_paste_iscut) return pasteOwnCopy(ctx);
  return pasteHandlerOfCopyPaste(ctx, ctx.luckysheet_copy_save, options);
}

/**
 * Open the Paste Special dialog (Ctrl+Alt+V / Ctrl+Shift+V). Returns false
 * when there is no copied range to paste from, so the caller can fall back
 * to a normal paste.
 */
export function openPasteSpecial(ctx: Context) {
  if (!checkProtection(ctx, "editCells")) return false;
  if (!isAllowEdit(ctx)) return false;
  if (!hasCopiedRange(ctx)) return false;
  // Excel has no Paste Special for a cut
  if (ctx.luckysheet_paste_iscut) return false;
  if ((ctx.luckysheet_select_save?.length ?? 0) !== 1) return false;
  ctx.showPasteSpecial = true;
  return true;
}
