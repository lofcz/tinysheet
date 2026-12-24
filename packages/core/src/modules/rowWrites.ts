/**
 * Writing many cells of a sheet in one update. An immer draft per cell costs
 * more than everything else a command does with a long list: here a row gets
 * its cells at once, as a new array. The patches of the update still name the
 * cells that changed only (publicDataPatches in rowStore.ts).
 */
import { freeze, isDraft } from "immer";
import type { Cell, CellMatrix } from "../types";
import { peek } from "./dependencyGraph";
import { isChunkedMatrix } from "./rowStore";
import { movableRow } from "./cellCopies";

type Row = CellMatrix[number];

/** Whether nothing in `value` is a draft; what is frozen holds none. */
function isSettled(value: any): boolean {
  if (value == null || typeof value !== "object") return true;
  if (isDraft(value)) return false;
  return Object.isFrozen(value) || Object.values(value).every(isSettled);
}

/** The latest cells of row `r`, not to be written to. */
export function latestRow(data: CellMatrix, r: number): Row | undefined {
  return peek(peek(data)[r]);
}

/**
 * Puts `cells`, a new array, in place of row `r`. The cells may be those of
 * other rows, and what follows in the same update may write to them.
 */
export function replaceRow(data: CellMatrix, r: number, cells: Row) {
  // Long sheets copy a frozen row when it is written to (getRow in
  // rowStore.ts), and immer does not go through it.
  data[r] =
    isChunkedMatrix(data) && cells.every(isSettled)
      ? freeze(cells, true)
      : movableRow(cells);
}

/** Puts `cells` in row `r` from column `c` on. */
export function writeRowCells(
  data: CellMatrix,
  r: number,
  c: number,
  cells: Row
) {
  const row = latestRow(data, r);
  if (!row || cells.every((cell, i) => cell === row[c + i])) return;
  const next = row.slice();
  cells.forEach((cell, i) => {
    next[c + i] = cell;
  });
  replaceRow(data, r, next);
}
