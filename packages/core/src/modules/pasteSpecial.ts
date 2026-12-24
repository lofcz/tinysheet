/**
 * Pasting our own copy (Ctrl+V and Paste Special), with Excel semantics.
 *
 * The source is the copied range (`ctx.luckysheet_copy_save`) with its cells
 * as they were copied, so formulas can be pasted with their relative
 * references shifted by the
 * paste offset ({@link offsetFormula}); absolute references are kept, also
 * across sheets.
 *
 * Paste Special picks what is pasted (all, formulas, values, formats,
 * comments, validation, all except borders, column widths, formulas or
 * values with number formats), optionally combined with an arithmetic
 * operation (add, subtract, multiply, divide), "skip blanks" and "transpose",
 * or pastes links to the source cells (`=Sheet1!A1`).
 */
import _ from "lodash";
import type { Context } from "../context";
import type { Cell, CellMatrix } from "../types";
import { getSheetIndex } from "../utils";
import { getBorderInfoCompute } from "./border";
import { moveCFRuleTo, subtractCFRules } from "./cfManage";
import { execfunction, delFunctionGroup } from "./formula";
import { update } from "./format";
import { jfrefreshgrid } from "./refresh";
// eslint-disable-next-line import/no-cycle
import { reconcileSpills } from "./spill";
import { applyCellImage } from "./cellImage";
import { copiedCell, getCopySource } from "./clipboard";
import { peek, peekCell } from "./dependencyGraph";
import { rowsHiddenByFilter } from "./filteredRows";
import { expandRowsAndColumns } from "./sheet";
import {
  borderEntriesForCell,
  liveSheetConfig,
  rangeCutsMerge,
  stripBorders,
} from "./moveCells";
import {
  formatRefBody,
  offsetFormula,
  sheetPrefix,
  transposeFormula,
} from "./refAdjust";
import { isSheetProtected } from "./protection";
import { pasteThreadedComments } from "./threadedComments";
import { noteEntries } from "./groupEntries";

export type PasteSpecialMode =
  | "all"
  | "formulas"
  | "values"
  | "formats"
  | "comments"
  | "validation"
  | "allExceptBorders"
  | "columnWidths"
  | "formulasAndNumberFormats"
  | "valuesAndNumberFormats"
  | "allUsingSourceColumnWidths";

export type PasteSpecialOperation =
  | "none"
  | "add"
  | "subtract"
  | "multiply"
  | "divide";

export type PasteSpecialOptions = {
  paste?: PasteSpecialMode;
  operation?: PasteSpecialOperation;
  skipBlanks?: boolean;
  transpose?: boolean;
  /** paste formulas linking to the source cells instead */
  pasteLink?: boolean;
  /**
   * Format Painter: fill exactly the selection, also when it is no multiple
   * of the copied size (a single cell still takes the whole block), and only
   * between visible cells
   */
  fillSelection?: boolean;
};

type Parts = {
  content?: "formulas" | "values";
  styles?: "all" | "numberFormat";
  borders?: boolean;
  merges?: boolean;
  comments?: boolean;
  validation?: boolean;
  links?: boolean;
  cf?: boolean;
  colWidths?: boolean;
};

const ALL: Parts = {
  content: "formulas",
  styles: "all",
  borders: true,
  merges: true,
  comments: true,
  validation: true,
  links: true,
  cf: true,
};

function partsOf(mode: PasteSpecialMode): Parts {
  switch (mode) {
    case "allExceptBorders":
      return { ...ALL, borders: false };
    case "allUsingSourceColumnWidths":
      return { ...ALL, colWidths: true };
    case "formulas":
      return { content: "formulas" };
    case "values":
      return { content: "values" };
    case "formats":
      return { styles: "all", borders: true, merges: true, cf: true };
    case "formulasAndNumberFormats":
      return { content: "formulas", styles: "numberFormat" };
    case "valuesAndNumberFormats":
      return { content: "values", styles: "numberFormat" };
    case "comments":
      return { comments: true };
    case "validation":
      return { validation: true };
    case "columnWidths":
      return { colWidths: true };
    default:
      return ALL;
  }
}

/** Cell properties that are formatting (pasted by "Formats"). */
export const STYLE_KEYS = [
  "bg",
  "fc",
  "ff",
  "fs",
  "bl",
  "it",
  "un",
  "cl",
  "ht",
  "vt",
  "tb",
  "tr",
  "rt",
  "sk", // shrink to fit
  "ind", // indent
  "lo", // locked
  "hi", // hidden formula
  "cb", // checkbox cell format
] as const;

/** The formats a part of a rich text can have of its own. */
const RUN_STYLE_KEYS = ["bl", "it", "ff", "fs", "fc", "cl", "un", "va"];

const CONTENT_KEYS = ["v", "m", "f", "qp", "img"] as const;

type SourceItem = { cell: Cell | null; r: number; c: number };

type Block = {
  sheetId: string;
  items: SourceItem[][];
  /** the single source range (null for multi-range copies) */
  range: { row: [number, number]; column: [number, number] } | null;
};

function isBlank(cell: Cell | null | undefined) {
  if (!cell) return true;
  if (cell.f || cell.img) return false;
  if (cell.ct?.t === "inlineStr" && cell.ct.s?.length) return false;
  return cell.v == null || cell.v === "";
}

/**
 * Build the source block of the current copy, without the rows a filter hides
 * (Excel) or, with `visibleOnly`, any hidden rows and columns.
 */
export function getCopyBlock(ctx: Context, visibleOnly = false): Block | null {
  const save = ctx.luckysheet_copy_save;
  if (!save || !save.copyRange || save.copyRange.length === 0) return null;
  const sheetId = save.dataSheetId;
  const idx = getSheetIndex(ctx, sheetId);
  if (idx == null) return null;
  const file = ctx.luckysheetfile[idx];
  // read without drafting: a draft of every copied cell takes seconds
  const d = getCopySource(ctx)?.rows ?? peek(file.data);
  if (!d) return null;
  const cfg = (sheetId === ctx.currentSheetId ? ctx.config : file.config) || {};

  const isFiltered = rowsHiddenByFilter(ctx, sheetId);
  const isCopied = (r: number) =>
    visibleOnly ? cfg.rowhidden?.[r] == null : !isFiltered(r);
  const copiedRows = (r1: number, r2: number) =>
    _.range(r1, r2 + 1).filter(isCopied);
  const copiedCols = (c1: number, c2: number) =>
    _.range(c1, c2 + 1).filter(
      (c) => !visibleOnly || cfg.colhidden?.[c] == null
    );
  const cellAt = (r: number, c: number) => {
    const cell = copiedCell(d, r, c, isCopied);
    const top = peekCell(d, r, c)?.mc?.r ?? r;
    // its formula is the one of the row it is copied from
    return cell?.f && top !== r
      ? { ...cell, f: offsetFormula(cell.f, r - top, 0) }
      : cell;
  };
  const grab = (rows: number[], cols: number[]) =>
    rows.map((r) => cols.map((c) => ({ cell: cellAt(r, c), r, c })));

  const ranges = save.copyRange;
  if (ranges.length === 1) {
    const [range] = ranges;
    const items = grab(
      copiedRows(range.row[0], range.row[1]),
      copiedCols(range.column[0], range.column[1])
    );
    if (items.length === 0 || items[0].length === 0) return null;
    return {
      sheetId,
      items,
      range: {
        row: [range.row[0], range.row[1]],
        column: [range.column[0], range.column[1]],
      },
    };
  }

  // several ranges sharing their rows (side by side) or columns (stacked)
  const sameRows = ranges.every(
    (rg) => rg.row[0] === ranges[0].row[0] && rg.row[1] === ranges[0].row[1]
  );
  const sameCols = ranges.every(
    (rg) =>
      rg.column[0] === ranges[0].column[0] &&
      rg.column[1] === ranges[0].column[1]
  );
  if (sameRows) {
    const sorted = _.sortBy(ranges, (rg) => rg.column[0]);
    const rows = copiedRows(ranges[0].row[0], ranges[0].row[1]);
    const cols = _.flatten(
      sorted.map((rg) => copiedCols(rg.column[0], rg.column[1]))
    );
    return { sheetId, items: grab(rows, cols), range: null };
  }
  if (sameCols) {
    const sorted = _.sortBy(ranges, (rg) => rg.row[0]);
    const rows = _.flatten(
      sorted.map((rg) => copiedRows(rg.row[0], rg.row[1]))
    );
    const cols = copiedCols(ranges[0].column[0], ranges[0].column[1]);
    return { sheetId, items: grab(rows, cols), range: null };
  }
  return null;
}

function transposeItems<T>(items: T[][]): T[][] {
  if (items.length === 0) return items;
  return items[0].map((_col, j) => items.map((row) => row[j]));
}

function numericValue(cell: Cell | null | undefined): number | null {
  if (isBlank(cell)) return 0;
  const { v } = cell!;
  if (typeof v === "number") return v;
  return null;
}

const OP_SYMBOL: Record<Exclude<PasteSpecialOperation, "none">, string> = {
  add: "+",
  subtract: "-",
  multiply: "*",
  divide: "/",
};

function applyOperation(
  op: Exclude<PasteSpecialOperation, "none">,
  a: number,
  b: number
): number | string {
  switch (op) {
    case "add":
      return a + b;
    case "subtract":
      return a - b;
    case "multiply":
      return a * b;
    default:
      return b === 0 ? "#DIV/0!" : a / b;
  }
}

function numberLiteral(n: number) {
  return n < 0 ? `(${n})` : String(n);
}

/** Set ct.t and m to match the value of a (non-formula) cell. */
function refreshDisplay(cell: Cell) {
  const { v } = cell;
  if (cell.ct?.t === "inlineStr") return;
  if (v == null || (v === "" && !cell.f)) {
    delete cell.m;
    if (v === "") delete cell.v;
    return;
  }
  const isError = typeof v === "string" && /^#[A-Z0-9/]+[!?]?$/.test(v);
  let t = "g";
  if (typeof v === "number") t = "n";
  else if (typeof v === "boolean") t = "b";
  else if (isError) t = "e";
  const fa = cell.ct?.fa ?? "General";
  if (!cell.ct || fa === "General") cell.ct = { ...(cell.ct || {}), fa, t };
  if (typeof v === "boolean") cell.m = v ? "TRUE" : "FALSE";
  else if (isError || typeof v === "string") cell.m = v as string;
  else cell.m = update(fa, v);
}

type PasteSize = Pick<PasteSpecialOptions, "transpose" | "fillSelection">;

/** The size of the copy and the cells it fills at the selection `sel`. */
function pasteArea(
  items: unknown[][],
  sel: { row: number[]; column: number[] },
  options: PasteSize
) {
  let [bh, bw] = [items.length, items[0].length];
  if (options.transpose) [bh, bw] = [bw, bh];
  const [minh] = sel.row;
  const [minc] = sel.column;
  const selH = sel.row[1] - minh + 1;
  const selW = sel.column[1] - minc + 1;
  // an exact multiple of the copied size is filled by repeating it (Excel)
  const fill = !!options.fillSelection && (selH > 1 || selW > 1);
  const tile = fill || (selH % bh === 0 && selW % bw === 0);
  const timesH = tile ? Math.ceil(selH / bh) : 1;
  const timesW = tile ? Math.ceil(selW / bw) : 1;
  const maxh = fill ? sel.row[1] : minh + bh * timesH - 1;
  const maxc = fill ? sel.column[1] : minc + bw * timesW - 1;
  return { bh, bw, timesH, timesW, minh, minc, maxh, maxc };
}

/** The cells {@link pasteSpecial} would fill, or null when it can not paste. */
export function getPasteTarget(ctx: Context, options: PasteSize = {}) {
  const block = getCopyBlock(ctx, options.fillSelection);
  const last = _.last(ctx.luckysheet_select_save);
  if (!block || !last) return null;
  const { minh, minc, maxh, maxc } = pasteArea(block.items, last, options);
  return { row: [minh, maxh], column: [minc, maxc] };
}

/**
 * Paste the current copy (`ctx.luckysheet_copy_save`) at the selection.
 * Returns false (and changes nothing) when there is nothing to paste or the
 * paste is not possible (e.g. it would cut a merged area).
 */
export function pasteSpecial(
  ctx: Context,
  options: PasteSpecialOptions = {}
): boolean {
  const mode = options.paste ?? "all";
  const operation = options.operation ?? "none";
  const painter = !!options.fillSelection;
  // locking and merging are no formats a protected sheet lets change
  const keepsLocks = painter && isSheetProtected(ctx);
  const parts = keepsLocks
    ? { ...partsOf(mode), merges: false }
    : partsOf(mode);
  const block = getCopyBlock(ctx, painter);
  const last =
    ctx.luckysheet_select_save?.[ctx.luckysheet_select_save.length - 1];
  if (!block || !last) return false;

  const dstId = ctx.currentSheetId;
  const dstIdx = getSheetIndex(ctx, dstId);
  if (dstIdx == null) return false;
  const dstFile = ctx.luckysheetfile[dstIdx];
  const d = dstFile.data;
  if (!d) return false;
  const cfg = liveSheetConfig(ctx, dstId);

  const items = options.transpose ? transposeItems(block.items) : block.items;
  const { bh, bw, timesH, timesW, minh, minc, maxh, maxc } = pasteArea(
    block.items,
    last,
    options
  );
  const target = { row: [minh, maxh], column: [minc, maxc] } as {
    row: [number, number];
    column: [number, number];
  };

  if (rangeCutsMerge(cfg.merge || {}, target)) return false;

  const addr = maxh - d.length + 1;
  const addc = maxc - (d[0]?.length ?? 0) + 1;
  if (addr > 0 || addc > 0) {
    expandRowsAndColumns(d, Math.max(addr, 0), Math.max(addc, 0));
  }

  const srcIdx = getSheetIndex(ctx, block.sheetId)!;
  const srcFile = ctx.luckysheetfile[srcIdx];
  const srcCfg =
    (block.sheetId === ctx.currentSheetId ? ctx.config : srcFile.config) || {};
  const needBorders = parts.borders && !options.pasteLink;
  const srcBorders = needBorders
    ? getBorderInfoCompute(
        ctx,
        block.sheetId === ctx.currentSheetId ? undefined : block.sheetId,
        true
      )
    : {};
  // snapshot everything read from the source: it may overlap the target
  const srcCells: (Cell | null)[][] = items.map((row) =>
    row.map((it) => (it.cell ? _.cloneDeep(it.cell) : null))
  );
  const srcDV = _.cloneDeep(srcFile.dataVerification || {});
  const srcLinks = _.cloneDeep(srcFile.hyperlink || {});
  const srcColLen = { ...(srcCfg.columnlen || {}) };
  const srcCustomWidth = { ...(srcCfg.customWidth || {}) };
  const srcCF = _.cloneDeep(srcFile.luckysheet_conditionformat_save || []);

  const hiddenRows = (painter && cfg.rowhidden) || {};
  const hiddenCols = (painter && cfg.colhidden) || {};
  const srcRows = block.items.map(([first]) => first.r);
  const srcCols = block.items[0].map(({ c }) => c);
  /** Where the copied ones of the rows (columns) `from..to` are in the block. */
  const inBlock = (lines: number[], from: number, to: number) => [
    _.sortedIndex(lines, from),
    _.sortedLastIndex(lines, to) - 1,
  ];
  const copiedCount = (lines: number[], from: number, count: number) => {
    const [first, last] = inBlock(lines, from, from + count - 1);
    return last - first + 1;
  };
  const pastedBorders: any[] = [];
  const singleSource = block.items.length === 1 && block.items[0].length === 1;
  const srcPrefix = block.sheetId !== dstId ? sheetPrefix(srcFile.name) : "";

  const formulaCells: { r: number; c: number }[] = [];
  const adjustCopiedFormula = (
    f: string,
    sr: number,
    sc: number,
    R: number,
    C: number
  ) =>
    options.transpose
      ? transposeFormula(f, sr, sc, R, C)
      : offsetFormula(f, R - sr, C - sc);
  const touchesContent =
    parts.content != null || options.pasteLink || parts.styles != null;

  if (parts.borders && !options.pasteLink) {
    cfg.borderInfo = stripBorders(cfg.borderInfo, target);
  }
  if (parts.merges && !options.pasteLink) {
    _.forEach(cfg.merge, (mc, key) => {
      if (mc.r >= minh && mc.r <= maxh && mc.c >= minc && mc.c <= maxc) {
        delete cfg.merge![key];
        // (with "skip blanks" not every cell is written below)
        for (let { r } = mc; r < mc.r + mc.rs; r += 1) {
          for (let { c } = mc; c < mc.c + mc.cs; c += 1) {
            const cell = _.omit(peekCell(d, r, c), "mc") as Cell;
            d[r][c] = _.isEmpty(cell) ? null : cell;
          }
        }
      }
    });
  }

  // threaded comments to paste: target cell <- source cell
  const commentCells: { sr: number; sc: number; r: number; c: number }[] = [];

  for (let th = 0; th < timesH; th += 1) {
    for (let tw = 0; tw < timesW; tw += 1) {
      for (let i = 0; i < bh; i += 1) {
        for (let j = 0; j < bw; j += 1) {
          const R = minh + th * bh + i;
          const C = minc + tw * bw + j;
          if (R > maxh || C > maxc) continue;
          if (hiddenRows[R] != null || hiddenCols[C] != null) continue;
          const item = items[i][j];
          const s = srcCells[i][j];
          if (options.skipBlanks && isBlank(s) && !options.pasteLink) continue;

          const t: Cell | null = peekCell(d, R, C) ?? null;
          // a merged cell that stays merged takes only its own content
          if (
            (!parts.merges || options.pasteLink) &&
            t?.mc &&
            (t.mc.r !== R || t.mc.c !== C)
          ) {
            continue;
          }
          const n: Cell = t ? _.cloneDeep(t) : {};
          const paintsBlank = !t && !!parts.styles && !parts.content;
          if (needBorders) delete n.sourceBorder;

          if (options.pasteLink) {
            // =Sheet1!A1 (absolute for a single cell, like Excel)
            const body = formatRefBody({
              prefix: "",
              sheet: null,
              kind: "cell",
              r1: item.r,
              c1: item.c,
              r2: item.r,
              c2: item.c,
              ar1: singleSource,
              ac1: singleSource,
              ar2: singleSource,
              ac2: singleSource,
            });
            CONTENT_KEYS.forEach((k) => delete n[k]);
            delete (n as any).spill;
            delete (n as any).spillFrom;
            if (n.ct?.t === "inlineStr") n.ct = { fa: "General", t: "g" };
            if (t?.f) delFunctionGroup(ctx, R, C, dstId);
            n.f = `=${srcPrefix}${body}`;
            d[R][C] = n;
            formulaCells.push({ r: R, c: C });
            continue;
          }

          // formatting
          if (parts.styles === "all") {
            STYLE_KEYS.forEach((k) => {
              if (keepsLocks && (k === "lo" || k === "hi")) return;
              delete (n as any)[k];
              const format = (s as any)?.[k];
              if (format != null) (n as any)[k] = _.cloneDeep(format);
            });
            if (s?.ct && s.ct.t !== "inlineStr") {
              n.ct = { ...(n.ct?.t === "inlineStr" ? {} : n.ct), fa: s.ct.fa };
            } else if (n.ct && n.ct.t !== "inlineStr") {
              // the source is General: drop the target's number format
              n.ct = { ...n.ct, fa: "General" };
            }
            if (!parts.content && n.ct?.t === "inlineStr") {
              // the formats of the cell replace those of its parts
              const style = _.pick(n, RUN_STYLE_KEYS);
              const runs: { v?: string }[] = n.ct.s ?? [];
              n.ct = { ...n.ct, s: runs.map(({ v }) => ({ ...style, v })) };
            }
          } else if (parts.styles === "numberFormat") {
            if (n.ct?.t !== "inlineStr") {
              n.ct = { ...(n.ct || {}), fa: s?.ct?.fa ?? "General" };
            }
          }

          // content
          if (parts.content) {
            const srcFormula =
              parts.content === "formulas" && s?.f
                ? adjustCopiedFormula(s.f, item.r, item.c, R, C)
                : null;
            const sNum = srcFormula ? null : numericValue(s);
            const tNum = t?.f ? null : numericValue(t);
            const hadFormula = !!t?.f;

            let applied = false;
            if (operation !== "none") {
              const sym = OP_SYMBOL[operation];
              const srcIsText = !srcFormula && sNum == null;
              const tgtIsText = !t?.f && tNum == null;
              if (tgtIsText && !srcIsText) {
                // Excel leaves text targets alone
                applied = true;
              } else if (!srcIsText) {
                if (t?.f || srcFormula) {
                  const a = t?.f ? `(${t.f.slice(1)})` : numberLiteral(tNum!);
                  const b = srcFormula
                    ? `(${srcFormula.slice(1)})`
                    : numberLiteral(sNum!);
                  CONTENT_KEYS.forEach((k) => delete n[k]);
                  n.f = `=${a}${sym}${b}`;
                  formulaCells.push({ r: R, c: C });
                } else {
                  CONTENT_KEYS.forEach((k) => delete n[k]);
                  n.v = applyOperation(operation, tNum!, sNum!);
                  refreshDisplay(n);
                }
                applied = true;
              }
            }

            if (!applied) {
              CONTENT_KEYS.forEach((k) => delete n[k]);
              // spill tags follow the pasted content: a copied spilled cell
              // keeps its tag (reconcileSpills turns it into a value unless
              // its anchor was pasted too), the target's old tag goes
              delete (n as any).spill;
              delete (n as any).spillFrom;
              if (parts.content === "formulas" && (s as any)?.spillFrom) {
                (n as any).spillFrom = { ...(s as any).spillFrom };
              }
              if (n.ct?.t === "inlineStr") {
                n.ct = { fa: n.ct.fa ?? "General", t: "g" };
              }
              if (srcFormula) {
                n.f = srcFormula;
                formulaCells.push({ r: R, c: C });
              } else if (s?.ct?.t === "inlineStr") {
                n.ct = _.cloneDeep(s.ct);
              } else if (s?.img) {
                // a picture (placed, or an IMAGE() result pasted as a value)
                applyCellImage(n, s.img);
              } else if (s && s.v != null) {
                n.v = s.v;
                if (s.qp != null && parts.content === "formulas") n.qp = s.qp;
                if (s.ct?.t && (!n.ct || n.ct.fa === s.ct.fa)) {
                  n.ct = {
                    ...(n.ct || {}),
                    fa: n.ct?.fa ?? "General",
                    t: s.ct.t,
                  };
                }
                refreshDisplay(n);
              }
            }
            if (hadFormula && !n.f) delFunctionGroup(ctx, R, C, dstId);
          } else if (parts.styles && n.v != null) {
            refreshDisplay(n);
          }

          if (parts.comments) {
            if (s?.ps) n.ps = _.cloneDeep(s.ps);
            else delete n.ps;
            commentCells.push({ sr: item.r, sc: item.c, r: R, c: C });
          }

          // merges are rebuilt below
          if (parts.merges) delete n.mc;
          if (parts.merges && s?.mc?.rs != null) {
            const height = copiedCount(srcRows, item.r, s.mc.rs);
            const width = copiedCount(srcCols, item.c, s.mc.cs ?? 1);
            const rs = Math.min(
              options.transpose ? width : height,
              maxh - R + 1
            );
            const cs = Math.min(
              options.transpose ? height : width,
              maxc - C + 1
            );
            if (rs > 1 || cs > 1) {
              if (!cfg.merge) cfg.merge = {};
              cfg.merge[`${R}_${C}`] = { r: R, c: C, rs, cs };
            }
          }

          if (needBorders) {
            let bd = srcBorders[`${item.r}_${item.c}`];
            if (bd && options.transpose) {
              bd = { ...bd, l: bd.t, t: bd.l, r: bd.b, b: bd.r };
            }
            borderEntriesForCell(bd, R, C).forEach((entry) =>
              pastedBorders.push(entry)
            );
          }

          if (parts.validation) {
            const src = srcDV[`${item.r}_${item.c}`];
            if (!dstFile.dataVerification) dstFile.dataVerification = {};
            if (src) dstFile.dataVerification[`${R}_${C}`] = _.cloneDeep(src);
            else delete dstFile.dataVerification[`${R}_${C}`];
          }

          if (parts.links) {
            const src = srcLinks[`${item.r}_${item.c}`];
            if (src) {
              if (!dstFile.hyperlink) dstFile.hyperlink = {};
              dstFile.hyperlink[`${R}_${C}`] = _.cloneDeep(src);
            } else if (dstFile.hyperlink) {
              delete dstFile.hyperlink[`${R}_${C}`];
            }
          }

          if (
            n.ct &&
            n.ct.t !== "inlineStr" &&
            (n.ct.fa ?? "General") === "General" &&
            n.v == null &&
            !n.f
          ) {
            delete n.ct;
          }
          if (touchesContent || parts.comments || parts.merges) {
            d[R][C] = _.isEmpty(n) ? null : n;
            // a blank cell with formats, as formatting it by hand leaves it
            if (paintsBlank && d[R][C]) (d[R][C] as any).v ??= null;
          }
        }
      }
    }
  }

  if (pastedBorders.length > 0) {
    cfg.borderInfo = [...(cfg.borderInfo || []), ...pastedBorders];
  }

  if (commentCells.length > 0) {
    pasteThreadedComments(ctx, block.sheetId, dstId, commentCells);
  }

  // merged areas: mark the covered cells
  if (parts.merges && cfg.merge) {
    _.forEach(cfg.merge, (mc) => {
      if (mc.r < minh || mc.r > maxh || mc.c < minc || mc.c > maxc) return;
      for (let { r } = mc; r < mc.r + mc.rs; r += 1) {
        for (let { c } = mc; c < mc.c + mc.cs; c += 1) {
          if (!d[r]) continue;
          if (r === mc.r && c === mc.c) {
            d[r][c] = { ...(d[r][c] || {}), mc: { ...mc } };
          } else {
            // a paste leaves no content out of sight (formats alone do, Excel)
            if (parts.content && d[r][c]?.f) {
              delFunctionGroup(ctx, r, c, dstId);
            }
            d[r][c] = {
              ..._.omit(d[r][c], parts.content ? CONTENT_KEYS : []),
              mc: { r: mc.r, c: mc.c },
            };
          }
        }
      }
    });
  }

  // conditional formats: rules covering the copied cells are copied along
  if (parts.cf && !options.skipBlanks && !options.pasteLink) {
    // they replace the ones of the cells pasted over
    const own = dstFile.luckysheet_conditionformat_save;
    if (own?.length) {
      dstFile.luckysheet_conditionformat_save = subtractCFRules(own, [target]);
    }
  }
  if (parts.cf && srcCF.length > 0) {
    const copied = ctx.luckysheet_copy_save!.copyRange;
    const added: any[] = [];
    srcCF.forEach((rule: any) => {
      const ranges: any[] = [];
      _.flatMap(rule.cellrange || [], (cr: any) =>
        copied.map((src) => [cr, src])
      ).forEach(([cr, src]: any[]) => {
        const r1 = Math.max(cr.row[0], src.row[0]);
        const r2 = Math.min(cr.row[1], src.row[1]);
        const c1 = Math.max(cr.column[0], src.column[0]);
        const c2 = Math.min(cr.column[1], src.column[1]);
        if (r1 > r2 || c1 > c2) return;
        let [i1, i2] = inBlock(srcRows, r1, r2);
        let [j1, j2] = inBlock(srcCols, c1, c2);
        if (i1 > i2 || j1 > j2) return;
        if (options.transpose) [i1, i2, j1, j2] = [j1, j2, i1, i2];
        for (let th = 0; th < timesH; th += 1) {
          for (let tw = 0; tw < timesW; tw += 1) {
            const row = minh + th * bh;
            const column = minc + tw * bw;
            if (row + i1 > maxh || column + j1 > maxc) continue;
            ranges.push({
              row: [row + i1, Math.min(row + i2, maxh)],
              column: [column + j1, Math.min(column + j2, maxc)],
            });
          }
        }
      });
      if (ranges.length > 0) added.push(moveCFRuleTo(rule, ranges));
    });
    if (added.length > 0) {
      dstFile.luckysheet_conditionformat_save = [
        ...(dstFile.luckysheet_conditionformat_save || []),
        ...added,
      ];
    }
  }

  // column widths
  if (parts.colWidths) {
    const cols = options.transpose
      ? block.items.map((row) => row[0].r)
      : block.items[0].map((it) => it.c);
    if (!options.transpose) {
      for (let tw = 0; tw < timesW; tw += 1) {
        cols.forEach((sc, j) => {
          const C = minc + tw * bw + j;
          if (!cfg.columnlen) cfg.columnlen = {};
          if (srcColLen[sc] != null) cfg.columnlen[C] = srcColLen[sc];
          else delete cfg.columnlen[C];
          if (srcCustomWidth[sc] != null) {
            if (!cfg.customWidth) cfg.customWidth = {};
            cfg.customWidth[C] = srcCustomWidth[sc];
          } else if (cfg.customWidth) {
            delete cfg.customWidth[C];
          }
        });
      }
    }
  }

  dstFile.config = cfg;
  if (dstId === ctx.currentSheetId) ctx.config = cfg;

  // evaluate pasted formulas (the sheet may grow for their values), then
  // recalculate their dependents
  formulaCells.forEach(({ r, c }) => {
    const cell = d[r][c];
    if (!cell?.f) return;
    const res = execfunction(ctx, cell.f, r, c, dstId, undefined, true);
    // (the cells were moved when the sheet grew)
    const pasted = d[r][c]!;
    [, pasted.v, pasted.f] = res;
    refreshDisplay(pasted);
  });

  last.row = [minh, maxh];
  last.column = [minc, maxc];
  if ((parts.content || options.pasteLink) && !options.skipBlanks)
    noteEntries(ctx, target);
  if (parts.content || options.pasteLink || operation !== "none") {
    jfrefreshgrid(ctx, d as CellMatrix, [
      { row: [minh, maxh], column: [minc, maxc] },
    ]);
  }
  // pasted formulas spill; pasted spilled cells without their anchor are values
  reconcileSpills(ctx, dstId, {
    pasted: [{ row: [minh, maxh], column: [minc, maxc] }],
  });
  return true;
}
