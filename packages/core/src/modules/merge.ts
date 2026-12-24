import _ from "lodash";
import { checkPivotReports, checkProtection } from "./protection";
import { Context } from "../context";
import { locale } from "../locale";
import { cellToolsLocale } from "../locale/cellTools";
import type { Cell, Range } from "../types";
import { getSheetIndex } from "../utils";
import { dataTableBody } from "./dataTableMoves";
import { setCellValue } from "./cell";
import {
  delFunctionGroup,
  execfunction,
  groupValuesRefresh,
  insertUpdateFunctionGroup,
} from "./formula";
import {
  applyQueuedResults,
  recalculate,
  setFormulaCellInfoList,
} from "./formulaHelper";
import { isInlineStringCT } from "./inline-string";
import { STYLE_KEYS } from "./pasteSpecial";
import type { SpillCell } from "./formulaFunctions";
// eslint-disable-next-line import/no-cycle
import { reconcileSpills, spillAnchorsOf } from "./spill";
import { holdReadOnlyCells } from "./writeGuard";

type Area = { r: number; c: number; rs: number; cs: number };

function hasContent(cell: Cell | null | undefined) {
  // a spilled value is its formula's, which cannot spill into merged cells
  if (!cell || (cell as SpillCell).spillFrom) return false;
  return (
    cell.f != null ||
    cell.img != null ||
    isInlineStringCT(cell.ct) ||
    (cell.v != null && cell.v !== "")
  );
}

/** The formats of a cell, without its content. */
export function formatsOf(anchor: Cell): Cell {
  const next: Cell = _.pick(anchor, STYLE_KEYS);
  const { ct } = anchor;
  if (ct?.fa && ct.fa !== "General" && ct.t !== "inlineStr") {
    next.ct = { fa: ct.fa, t: ct.t };
  }
  return next;
}

/** The borders a cell of an imported sheet carries; they stay in place. */
const ownBorder = (cell: Cell | null | undefined): Cell =>
  cell?.sourceBorder ? { sourceBorder: cell.sourceBorder } : {};

/** The areas a merge command makes of one selected range. */
function targetAreas(area: Area, type: string): Area[] {
  const { r, c, rs, cs } = area;
  if (rs * cs <= 1) return [];
  if (type === "merge-all") return [area];
  if (type === "merge-vertical") {
    return _.times(cs, (i) => ({ r, c: c + i, rs, cs: 1 }));
  }
  if (type === "merge-horizontal") {
    return _.times(rs, (i) => ({ r: r + i, c, rs: 1, cs }));
  }
  return [];
}

const withoutSpilledValue = (cell: Cell | null | undefined): Cell =>
  (cell as SpillCell)?.spillFrom
    ? _.omit(cell, ["v", "m", "spillFrom"])
    : { ...cell };

const meets = (
  { r, c, rs, cs }: Area,
  { row, column }: { row: number[]; column: number[] }
) => row[0] < r + rs && row[1] >= r && column[0] < c + cs && column[1] >= c;

const sameArea = (a: Area, b: Area) =>
  a.r === b.r && a.c === b.c && a.rs === b.rs && a.cs === b.cs;

/**
 * Merges ranges ("merge-all", "merge-vertical", "merge-horizontal") or splits
 * the merged areas in them ("merge-cancel"). Areas inside a range that is
 * merged become part of it; merging what is merged already splits it.
 */
export function mergeCells(
  ctx: Context,
  sheetId: string,
  ranges: Range,
  type: string
) {
  if (!checkProtection(ctx, "protected", null, sheetId)) return;
  if (!checkPivotReports(ctx, ranges, sheetId)) return;
  const idx = getSheetIndex(ctx, sheetId);
  if (idx == null) return;

  const sheet = ctx.luckysheetfile[idx];
  const d = sheet.data;
  if (!d) return;
  const cfg = sheet.config || {};

  const merged = new Map<string, Area>();
  const selected: Area[] = [];
  ranges.forEach(({ row, column }) => {
    const r2 = Math.min(row[1], d.length - 1);
    const c2 = Math.min(column[1], (d[0]?.length ?? 0) - 1);
    for (let r = row[0]; r <= r2; r += 1) {
      for (let c = column[0]; c <= c2; c += 1) {
        const mc = d[r]?.[c]?.mc;
        if (!mc) continue;
        const key = `${mc.r}_${mc.c}`;
        if (merged.has(key)) continue;
        const { rs, cs } = d[mc.r]?.[mc.c]?.mc ?? cfg.merge?.[key] ?? {};
        merged.set(key, { r: mc.r, c: mc.c, rs: rs ?? 1, cs: cs ?? 1 });
      }
    }
    selected.push({
      r: row[0],
      c: column[0],
      rs: r2 - row[0] + 1,
      cs: c2 - column[0] + 1,
    });
  });

  const targets = selected.flatMap((area) => targetAreas(area, type));
  const meetsTarget = (range: { row: number[]; column: number[] }) =>
    targets.some((target) => meets(target, range));
  if (sheet.tables?.some(({ range }) => meetsTarget(range))) {
    ctx.warnDialog = locale(ctx).tables.errorMerged;
    return;
  }
  if (sheet.dataTables?.some((table) => meetsTarget(dataTableBody(table)))) {
    ctx.warnDialog = cellToolsLocale(ctx).dataTable.partError;
    return;
  }
  const areas = Array.from(merged.values());
  const written = [...areas, ...targets].map(({ r, c, rs, cs }) => ({
    row: [r, r + rs - 1],
    column: [c, c + cs - 1],
  }));
  if (holdReadOnlyCells(ctx, written, sheetId)) {
    ctx.warnDialog = locale(ctx).generalDialog.readOnlyError;
    return;
  }
  const undo =
    targets.length > 0 &&
    targets.every((target) => areas.some((area) => sameArea(area, target)));

  // results still to be written belong to the cells as they are now
  groupValuesRefresh(ctx);
  if (cfg.merge == null) cfg.merge = {};
  const { merge } = cfg;

  areas.forEach(({ r, c, rs, cs }) => {
    delete merge[`${r}_${c}`];
    const anchor = d[r]?.[c];
    if (anchor) delete anchor.mc;
    const formats = formatsOf(anchor ?? {});
    for (let i = r; i < Math.min(r + rs, d.length); i += 1) {
      for (let j = c; j < Math.min(c + cs, d[i].length); j += 1) {
        if (i === r && j === c) continue;
        d[i][j] = { ..._.cloneDeep(formats), ...ownBorder(d[i][j]) };
      }
    }
  });

  const spills = spillAnchorsOf(ctx, sheetId).length > 0;
  const changed: { r: number; c: number; id: string }[] = [];
  const movedFormulas: { r: number; c: number; id: string }[] = [];
  (undo ? [] : targets).forEach(({ r, c, rs, cs }) => {
    // Excel keeps one value: the first one, by rows
    let from: { r: number; c: number } | undefined;
    for (let i = r; i < r + rs && !from; i += 1) {
      for (let j = c; j < c + cs && !from; j += 1) {
        if (hasContent(d[i][j])) from = { r: i, c: j };
      }
    }
    const stays = !from || (from.r === r && from.c === c);
    const kept: Cell = {
      // the note of the first cell stays when another value moves there
      ...(d[r][c]?.ps && { ps: d[r][c]!.ps }),
      ..._.omit(
        _.cloneDeep(withoutSpilledValue(d[from?.r ?? r][from?.c ?? c])),
        "sourceBorder"
      ),
      ...ownBorder(d[r][c]),
    };
    if (kept.hl) kept.hl = { ...kept.hl, r, c };
    // the link of the value that is kept moves too, those of lost cells go
    const links = sheet.hyperlink;
    const link = links?.[`${from?.r ?? r}_${from?.c ?? c}`];
    for (let i = r; i < r + rs; i += 1) {
      for (let j = c; j < c + cs; j += 1) {
        const cell = d[i][j];
        const first = i === r && j === c;
        const spilled = !!(cell as SpillCell | null)?.spillFrom;
        if (spilled || (hasContent(cell) && !(first && stays))) {
          if (cell!.f) delFunctionGroup(ctx, i, j, sheetId);
          changed.push({ r: i, c: j, id: sheetId });
        }
        if (links) delete links[`${i}_${j}`];
        d[i][j] = first ? kept : { mc: { r, c }, ...ownBorder(cell) };
      }
    }
    if (links && link) links[`${r}_${c}`] = link;
    kept.mc = { r, c, rs, cs };
    merge[`${r}_${c}`] = { r, c, rs, cs };
    if (!stays) {
      changed.push({ r, c, id: sheetId });
      if (kept.f) {
        insertUpdateFunctionGroup(ctx, r, c, sheetId);
        movedFormulas.push({ r, c, id: sheetId });
      }
    }
  });

  sheet.config = cfg;
  if (sheet.id === ctx.currentSheetId) ctx.config = cfg;
  if (!ctx.formulaCache) return;
  if (changed.length > 0) {
    const shown = ctx.currentSheetId;
    ctx.currentSheetId = sheetId;
    try {
      setFormulaCellInfoList(ctx, movedFormulas, d);
      // =ROW() gives another value there
      movedFormulas.forEach(({ r, c }) => {
        const [, v, f] = execfunction(ctx, d[r][c]!.f!, r, c, sheetId);
        setCellValue(ctx, r, c, d, { v, f });
      });
      recalculate(ctx, changed, null);
    } finally {
      ctx.currentSheetId = shown;
      applyQueuedResults(ctx);
    }
  }
  if (spills) {
    // they are blocked by merged cells and spill again without them
    reconcileSpills(ctx, sheetId, {
      changed: [...areas, ...selected].map(({ r, c, rs, cs }) => ({
        row: [r, r + rs - 1],
        column: [c, c + cs - 1],
      })),
    });
  }
}
