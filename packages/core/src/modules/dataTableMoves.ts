/**
 * Data tables (whatIf.ts) under structural changes. As in Excel the body of
 * a table is one block, `{=TABLE(row_input, col_input)}`, reading the row
 * above and the column left of it: it moves as a whole, and a change that
 * would tear it is refused.
 */
import type { Context } from "../context";
import type { DataTableSpec } from "../types";
import { cellToolsLocale } from "../locale/cellTools";
import { oneByOne } from "./lineChanges";
import { locateRangeForChange, ReferenceChange } from "./refAdjust";

type Rect = { row: [number, number]; column: [number, number] };
type CellPos = { r: number; c: number };

const ALL: [number, number] = [0, Infinity];

export function dataTableBody({
  range,
}: {
  range: { row: number[]; column: number[] };
}): Rect {
  return {
    row: [range.row[0] + 1, range.row[1]],
    column: [range.column[0] + 1, range.column[1]],
  };
}

const line = (axis: "row" | "column", from: number, to: number): Rect =>
  axis === "row"
    ? { row: [from, to], column: ALL }
    : { row: ALL, column: [from, to] };

/** The blocks of a sheet that move, go away or are written over as one. */
function blocksOf(change: ReferenceChange, sheetId: string): Rect[] {
  if (change.type !== "move" && change.sheetId !== sheetId) return [];
  switch (change.type) {
    case "insert":
      return oneByOne(change).map(({ index }) =>
        line(change.axis, index, Infinity)
      );
    case "delete":
      return oneByOne(change).flatMap(({ start, end }) => [
        line(change.axis, start, end),
        line(change.axis, start, Infinity),
      ]);
    case "insertCells":
    case "deleteCells": {
      const { row, column } = change.range;
      const vertical = change.shift === "down" || change.shift === "up";
      const band: Rect = vertical
        ? { row: [row[0], Infinity], column }
        : { row, column: [column[0], Infinity] };
      return change.type === "deleteCells" ? [change.range, band] : [band];
    }
    case "move": {
      const { range, toRow, toColumn } = change;
      const target: Rect = {
        row: [toRow, toRow + range.row[1] - range.row[0]],
        column: [toColumn, toColumn + range.column[1] - range.column[0]],
      };
      return [
        ...(sheetId === change.sheetId ? [range] : []),
        ...(sheetId === change.toSheetId ? [target] : []),
      ];
    }
    default:
      return [];
  }
}

function cuts(block: Rect, body: Rect) {
  const axes = ["row", "column"] as const;
  return (
    axes.every((k) => block[k][0] <= body[k][1] && body[k][0] <= block[k][1]) &&
    !axes.every((k) => block[k][0] <= body[k][0] && body[k][1] <= block[k][1])
  );
}

/** Whether no block takes a part of a data table; tells the user if one does. */
function keepsTables(ctx: Context, blocks: (sheetId: string) => Rect[]) {
  const torn = ctx.luckysheetfile.some(
    ({ id, dataTables }) =>
      id != null &&
      dataTables?.length &&
      blocks(id).some((block) =>
        dataTables.some((table) => cuts(block, dataTableBody(table)))
      )
  );
  if (torn) ctx.warnDialog = cellToolsLocale(ctx).dataTable.partError;
  return !torn;
}

/** Whether a change leaves the data tables whole. Called before it is made. */
export function checkDataTables(ctx: Context, change: ReferenceChange) {
  return keepsTables(ctx, (id) => blocksOf(change, id));
}

/** Whether a range can be taken away without tearing a data table. */
export function checkDataTablesInRange(
  ctx: Context,
  sheetId: string,
  range: Rect
) {
  return keepsTables(ctx, (id) => (id === sheetId ? [range] : []));
}

/**
 * Moves the tables and their input cells (a reference adjuster). The values
 * of a table stay without it when its input cells are gone or on another
 * sheet.
 */
export function adjustDataTablesForChange(
  ctx: Context,
  change: ReferenceChange
) {
  if (change.type === "renameSheet" || change.type === "deleteSheet") return;
  const locate = (rect: Rect, sheetId: string) =>
    locateRangeForChange(rect, change, sheetId);
  const inputAt = (pos: CellPos, sheetId: string): CellPos | null => {
    const at = locate({ row: [pos.r, pos.r], column: [pos.c, pos.c] }, sheetId);
    if (at?.sheetId !== sheetId) return null;
    return { r: at.range.row[0], c: at.range.column[0] };
  };
  ctx.luckysheetfile.forEach((sheet) => {
    const { id, dataTables } = sheet;
    if (id == null || !dataTables?.length) return;
    const next = dataTables.flatMap((table): DataTableSpec[] => {
      const body = locate(dataTableBody(table), id);
      if (!body || body.sheetId !== id) return [];
      const { row, column } = body.range;
      const rowInput = table.rowInput && inputAt(table.rowInput, id);
      const colInput = table.colInput && inputAt(table.colInput, id);
      if (
        row[0] === 0 ||
        column[0] === 0 ||
        (table.rowInput && !rowInput) ||
        (table.colInput && !colInput)
      ) {
        return [];
      }
      const range: Rect = {
        row: [row[0] - 1, row[1]],
        column: [column[0] - 1, column[1]],
      };
      return [{ ...table, range, rowInput, colInput }];
    });
    if (next.length > 0) sheet.dataTables = next;
    else delete sheet.dataTables;
  });
}
