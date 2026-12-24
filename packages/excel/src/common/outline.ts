/**
 * xlsx round trip of outlines (Data › Group, Subtotal):
 *
 * - `<row outlineLevel collapsed hidden>` / `<col outlineLevel collapsed>`
 * - `<sheetFormatPr outlineLevelRow outlineLevelCol>`
 * - `<sheetPr><outlinePr summaryBelow summaryRight/>`
 *
 * TinySheet keeps them in `sheet.config` (rowOutlineLevel, colOutlineLevel,
 * rowOutlineCollapsed, colOutlineCollapsed, outlineSummaryBelow,
 * outlineSummaryRight; see core modules/outline.ts). Hidden rows and
 * columns are written and read by the sheet-structure code already.
 */
import { getOutlineGroups } from "@lofcz/tinysheet-core";
import type { SheetExportContext } from "../ToExcel/buildWorkbook";
import type { SheetImportContext } from "../ToFortuneSheet/importFeatures";
import {
  isXmlFalse,
  isXmlTrue,
  xmlTag,
  xmlTags,
} from "../ToFortuneSheet/xmlScan";

const MAX_LEVEL = 7;

function keysOf(...maps: (Record<string, number> | undefined)[]) {
  const keys = new Set<number>();
  maps.forEach((m) =>
    Object.keys(m || {}).forEach((k) => {
      const i = Number(k);
      if (Number.isInteger(i) && i >= 0) keys.add(i);
    })
  );
  return [...keys].sort((a, b) => a - b);
}

/** Sheet export feature: outline levels, collapsed flags, summary position. */
export function writeOutline(ctx: SheetExportContext) {
  const { sheet, worksheet } = ctx;
  const cfg = sheet.config || {};
  const rowLevels: Record<string, number> = cfg.rowOutlineLevel || {};
  const colLevels: Record<string, number> = cfg.colOutlineLevel || {};
  const rowFlags: Record<string, number> = cfg.rowOutlineCollapsed || {};
  const colFlags: Record<string, number> = cfg.colOutlineCollapsed || {};

  keysOf(rowLevels, rowFlags).forEach((r) => {
    if (r >= 1048576) return;
    const level = Math.min(MAX_LEVEL, Math.max(0, rowLevels[r] || 0));
    const collapsed = !!rowFlags[r];
    if (!level && !collapsed) return;
    const row = worksheet.getRow(r + 1);
    row.outlineLevel = level;
    row.collapsed = collapsed;
  });

  keysOf(colLevels, colFlags).forEach((c) => {
    if (c >= 16384) return;
    const level = Math.min(MAX_LEVEL, Math.max(0, colLevels[c] || 0));
    const collapsed = !!colFlags[c];
    if (!level && !collapsed) return;
    const column = worksheet.getColumn(c + 1);
    column.outlineLevel = level;
    column.collapsed = collapsed;
  });

  if (cfg.outlineSummaryBelow === false) worksheet.outline.summaryBelow = false;
  if (cfg.outlineSummaryRight === false) worksheet.outline.summaryRight = false;
}

/**
 * Collapsed flags by level: Excel marks the summary row of a collapsed
 * group; the flag belongs to the outermost group ending there whose rows
 * are all hidden.
 */
function collapsedFlags(
  config: any,
  axis: "row" | "column",
  marked: Set<number>,
  hidden: Record<string, number>
) {
  const flags: Record<string, number> = {};
  if (marked.size === 0) return flags;
  const groups = new Map<number, ReturnType<typeof getOutlineGroups>>();
  getOutlineGroups(config, axis).forEach((group) => {
    const ending = groups.get(group.summary);
    if (ending) ending.push(group);
    else groups.set(group.summary, [group]);
  });
  marked.forEach((s) => {
    const g = groups.get(s)?.find((x) => {
      for (let i = x.start; i <= x.end; i += 1)
        if (!(i in hidden)) return false;
      return true;
    });
    if (g) flags[s] = (flags[s] ?? 0) | (1 << (g.level - 1));
  });
  return flags;
}

/** Sheet import feature: outline levels, collapsed flags, summary position. */
export function readOutline(ctx: SheetImportContext) {
  const xml = ctx.files[ctx.sheetFile];
  if (!xml || xml.indexOf("outline") < 0) return;
  const { sheet } = ctx;
  const config: any = sheet.config || ((sheet as any).config = {});

  const outlinePr = xmlTag(xml, "outlinePr");
  if (isXmlFalse(outlinePr?.summaryBelow)) config.outlineSummaryBelow = false;
  if (isXmlFalse(outlinePr?.summaryRight)) config.outlineSummaryRight = false;

  const rowLevels: Record<string, number> = {};
  const rowMarked = new Set<number>();
  xmlTags(xml, "row").forEach(({ attrs }) => {
    const r = Number(attrs.r) - 1;
    if (!(r >= 0)) return;
    const level = Math.min(MAX_LEVEL, Number(attrs.outlineLevel) || 0);
    if (level > 0) rowLevels[r] = level;
    if (isXmlTrue(attrs.collapsed)) rowMarked.add(r);
  });

  const colLevels: Record<string, number> = {};
  const colMarked = new Set<number>();
  // runs are in order and do not overlap: no column is visited twice
  let nextColumn = 0;
  xmlTags(xml, "col").forEach(({ attrs }) => {
    const min = Number(attrs.min) - 1;
    const max = Number(attrs.max) - 1;
    if (!(min >= 0) || !(max >= min)) return;
    const level = Math.min(MAX_LEVEL, Number(attrs.outlineLevel) || 0);
    const collapsed = isXmlTrue(attrs.collapsed);
    if (level <= 0 && !collapsed) return;
    // a <col> run can span the whole sheet: only the used part matters
    const last = Math.min(max, 16383);
    for (let c = Math.max(min, nextColumn); c <= last; c += 1) {
      if (level > 0) colLevels[c] = level;
      if (collapsed) colMarked.add(c);
    }
    nextColumn = Math.max(nextColumn, last + 1);
  });

  if (Object.keys(rowLevels).length) config.rowOutlineLevel = rowLevels;
  if (Object.keys(colLevels).length) config.colOutlineLevel = colLevels;
  const rowFlags = collapsedFlags(
    config,
    "row",
    rowMarked,
    config.rowhidden || {}
  );
  const colFlags = collapsedFlags(
    config,
    "column",
    colMarked,
    config.colhidden || {}
  );
  if (Object.keys(rowFlags).length) config.rowOutlineCollapsed = rowFlags;
  if (Object.keys(colFlags).length) config.colOutlineCollapsed = colFlags;
}
