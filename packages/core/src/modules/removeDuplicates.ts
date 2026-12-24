import _ from "lodash";
import { checkProtection } from "./protection";
import { Context, getFlowdata } from "../context";
import { locale } from "../locale";
import { Cell, CellMatrix } from "../types";
import { getSheetIndex, isAllowEdit } from "../utils";
import { checkEditGuards } from "./extensions";
import { delFunctionGroup, execfunction, groupValuesRefresh } from "./formula";
import { update } from "./format";
import { peek, peekCell } from "./dependencyGraph";
import { getLastUsedCell } from "./navigation";
import { jfrefreshgrid } from "./refresh";
import { writeRowCells } from "./rowWrites";
import { reconcileSpills } from "./spill";
import { detectHeaderRow, shiftFormula } from "./sort";
import {
  deleteThreadedCommentsInRanges,
  sortThreadedComments,
} from "./threadedComments";

/*
 * Excel's Data › Remove Duplicates. Rows of the range whose values in the
 * chosen columns match an earlier row are removed; the rows left move up
 * inside the range (cells outside it do not move). Values compare as they
 * are displayed, case-insensitively, like Excel. Rows below the used range of
 * the sheet (a whole column is selected) do not take part.
 */

export type RemoveDuplicatesOptions = {
  range: { row: number[]; column: number[] };
  /** Absolute column indexes to compare; defaults to every column. */
  columns?: number[];
  hasHeader?: boolean;
};

export type RemoveDuplicatesResult = {
  removed: number;
  unique: number;
  error?: string;
};

function compareText(cell: Cell | null | undefined): string {
  if (cell == null) return "";
  if (cell.ct?.t === "inlineStr") {
    return (cell.ct.s || [])
      .map((s: any) => s?.v ?? "")
      .join("")
      .toLowerCase();
  }
  const shown = cell.m ?? cell.v;
  return shown == null ? "" : `${shown}`.toLowerCase();
}

/** Guess whether the first row of `range` is a header (Excel does too). */
export function detectDuplicatesHeader(
  ctx: Context,
  range: { row: number[]; column: number[] }
) {
  const data = getFlowdata(ctx);
  return data ? detectHeaderRow(data, range) : false;
}

/**
 * The part of a selection Remove Duplicates works on: without the empty rows
 * and columns after the used range of the sheet.
 */
export function clipDuplicatesRange(
  data: CellMatrix,
  range: { row: number[]; column: number[] }
) {
  const [lastRow, lastColumn] = getLastUsedCell(data);
  const clip = ([from, to]: number[], last: number) => [
    from,
    Math.max(from, Math.min(to, last)),
  ];
  return {
    row: clip(range.row, lastRow),
    column: clip(range.column, lastColumn),
  };
}

/**
 * Which rows Remove Duplicates keeps, without changing anything: the first
 * data row (`start`), the kept rows and how many go.
 */
export function analyzeDuplicates(
  data: CellMatrix,
  options: RemoveDuplicatesOptions
): { start: number; keep: number[]; removed: number } {
  const range = clipDuplicatesRange(data, options.range);
  const [r1, r2] = range.row;
  const [c1, c2] = range.column;
  const columns = (
    options.columns?.length ? options.columns : _.range(c1, c2 + 1)
  ).filter((c) => c >= c1 && c <= c2);
  const start = options.hasHeader ? r1 + 1 : r1;
  if (start > r2 || columns.length === 0) {
    return { start, keep: [], removed: 0 };
  }
  const seen = new Set<string>();
  const keep: number[] = [];
  for (let r = start; r <= r2; r += 1) {
    const key = columns.map((c) => compareText(data[r]?.[c])).join("\u0000");
    if (!seen.has(key)) {
      seen.add(key);
      keep.push(r);
    }
  }
  return { start, keep, removed: r2 - start + 1 - keep.length };
}

export function removeDuplicates(
  ctx: Context,
  options: RemoveDuplicatesOptions
): RemoveDuplicatesResult {
  if (!checkProtection(ctx, "editCells", [options.range]))
    return { removed: 0, unique: 0 };
  const data = getFlowdata(ctx);
  // read without drafting: a draft of every cell takes seconds in long sheets
  const read = peek(data);
  if (data == null || read == null || !isAllowEdit(ctx, [options.range]))
    return { removed: 0, unique: 0 };
  const range = clipDuplicatesRange(data, options.range);
  const [r1, r2] = range.row;
  const [c1, c2] = range.column;
  for (let r = r1; r <= r2; r += 1) {
    for (let c = c1; c <= c2; c += 1) {
      if (peekCell(read, r, c)?.mc != null) {
        return {
          removed: 0,
          unique: 0,
          error: locale(ctx).sort.mergeError,
        };
      }
    }
  }
  // results still to be written belong to the cells before those move
  groupValuesRefresh(ctx);
  const { start, keep, removed } = analyzeDuplicates(peek(data), options);
  if (start > r2 || removed === 0) return { removed: 0, unique: keep.length };
  const refused = checkEditGuards(ctx, [range], "edit");
  if (refused) return { removed: 0, unique: 0, error: refused };

  // snapshot, then compact the kept rows to the top of the range
  const rows = keep.map((r) => {
    const row: (Cell | null)[] = [];
    for (let c = c1; c <= c2; c += 1) row.push(peekCell(read, r, c) ?? null);
    return row;
  });
  const formulaCells: { r: number; c: number }[] = [];
  for (let i = 0; i <= r2 - start; i += 1) {
    const to = start + i;
    const from = keep[i];
    const cells: (Cell | null)[] = [];
    for (let c = c1; c <= c2; c += 1) {
      let cell = i < rows.length ? rows[i][c - c1] : null;
      if (cell?.f && from !== to) {
        cell = { ...cell, f: shiftFormula(ctx, cell.f, to - from, 0) };
      }
      if (cell?.f) formulaCells.push({ r: to, c });
      else if (peekCell(data, to, c)?.f) delFunctionGroup(ctx, to, c);
      cells.push(cell);
    }
    writeRowCells(data, to, c1, cells);
  }
  formulaCells.forEach(({ r, c }) => {
    const cell = data[r][c];
    if (!cell?.f) return;
    const [, v, f] = execfunction(
      ctx,
      cell.f,
      r,
      c,
      undefined,
      undefined,
      false,
      true
    );
    cell.v = v;
    cell.f = f;
    cell.m = update(cell.ct?.fa || "General", v);
  });

  // validation rules, links and comment threads follow their rows
  const sheetIndex = getSheetIndex(ctx, ctx.currentSheetId);
  const file = sheetIndex == null ? null : ctx.luckysheetfile[sheetIndex];
  const moveKeyed = <T>(map: Record<string, T>) => {
    const next = { ...map };
    for (let r = start; r <= r2; r += 1) {
      for (let c = c1; c <= c2; c += 1) delete next[`${r}_${c}`];
    }
    keep.forEach((from, i) => {
      for (let c = c1; c <= c2; c += 1) {
        const item = map[`${from}_${c}`];
        if (item != null) next[`${start + i}_${c}`] = item;
      }
    });
    return next;
  };
  if (file?.dataVerification) {
    file.dataVerification = moveKeyed(file.dataVerification);
  }
  if (file?.hyperlink) file.hyperlink = moveKeyed(file.hyperlink);
  const kept = new Set(keep);
  deleteThreadedCommentsInRanges(
    ctx,
    _.range(start, r2 + 1)
      .filter((r) => !kept.has(r))
      .map((r) => ({ row: [r, r], column: [c1, c2] }))
  );
  sortThreadedComments(ctx, {
    sheetId: ctx.currentSheetId,
    byColumns: false,
    from: keep,
    to: keep.map((_from, i) => start + i),
    span: [c1, c2],
  });

  jfrefreshgrid(ctx, data, [{ row: [r1, r2], column: [c1, c2] }]);
  reconcileSpills(ctx, ctx.currentSheetId, {
    changed: [{ row: [r1, r2], column: [c1, c2] }],
  });
  return { removed, unique: keep.length };
}
