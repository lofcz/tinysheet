import _ from "lodash";
import type { Context } from "../context";
import { getFlowdata } from "../context";
import type { Cell } from "../types";
import { getSheetIndex } from "../utils";
import { subtractCFRules } from "./cfManage";
import { rowsHiddenByFilter, skippedRanges } from "./filteredRows";
import { update } from "./format";
import { isInlineStringCell } from "./inline-string";
import { stripBorders } from "./moveCells";
import { isSheetProtected } from "./protection";
import { isRealNum } from "./validation";

/** The fields of a cell that are not formats. */
const CELL_CONTENT = [
  "v",
  "m",
  "mc",
  "f",
  "ct",
  "qp",
  "ps",
  "hl",
  "img",
  "spill",
  "spillFrom",
];

/** The cell after Clear Formats: its content in the General format. */
export function cellWithoutFormats(cell: Cell): Cell {
  const next: Cell = _.pick(cell, CELL_CONTENT);
  const { ct } = next;
  if (!ct) return next;
  if (isInlineStringCell(next)) {
    // rich text: one run without formats
    const text = _.map(ct.s, (run) => run.v ?? "").join("");
    next.ct = { ...ct, fa: "General", s: [{ v: text }] };
    return next;
  }
  if (ct.fa === "General") return next;
  let { t } = ct;
  if (t === "n" || t === "d") t = isRealNum(next.v) ? "n" : "g";
  next.ct = { fa: "General", t };
  if (next.v != null) {
    next.m = `${update("General", t === "n" ? Number(next.v) : next.v)}`;
  }
  return next;
}

/**
 * Clears the formats of a range of the current sheet: cell formats, borders
 * and conditional formats. Rows a filter hides keep theirs. Merged areas
 * inside the range are split with `unmerge`.
 */
export function clearRangeFormats(
  ctx: Context,
  range: { row: [number, number]; column: [number, number] },
  unmerge = false
) {
  const data = getFlowdata(ctx);
  const index = getSheetIndex(ctx, ctx.currentSheetId);
  if (!data || index == null) return;
  const file = ctx.luckysheetfile[index];
  const hidden = rowsHiddenByFilter(ctx);
  const keepsLocks = isSheetProtected(ctx);
  const [r1, r2] = range.row;
  const [c1, c2] = range.column;

  const { merge } = ctx.config;
  if (unmerge && merge) {
    Object.keys(merge).forEach((key) => {
      const { r, c, rs, cs } = merge[key];
      if (r > r2 || r + rs - 1 < r1 || c > c2 || c + cs - 1 < c1) return;
      for (let i = r; i < r + rs; i += 1) {
        for (let j = c; j < c + cs; j += 1) {
          if (data[i]?.[j]?.mc) delete data[i][j]!.mc;
        }
      }
      delete merge[key];
    });
  }

  for (let r = r1; r <= r2; r += 1) {
    if (!data[r] || hidden(r)) continue;
    for (let c = c1; c <= c2; c += 1) {
      const cell = data[r][c];
      if (!cell) continue;
      data[r][c] = cellWithoutFormats(cell);
      // a protected sheet keeps what it locks and hides
      if (keepsLocks) Object.assign(data[r][c]!, _.pick(cell, ["lo", "hi"]));
    }
  }

  const kept = skippedRanges(range, hidden);
  if (ctx.config.borderInfo?.length) {
    ctx.config.borderInfo = stripBorders(ctx.config.borderInfo, range, kept);
  }
  file.config = ctx.config;
  if (file.luckysheet_conditionformat_save?.length) {
    file.luckysheet_conditionformat_save = subtractCFRules(
      file.luckysheet_conditionformat_save,
      [range],
      kept
    );
  }
}
