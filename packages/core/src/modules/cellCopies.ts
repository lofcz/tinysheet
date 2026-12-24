import { isDraft } from "immer";
import type { Cell, CellMatrix } from "../types";

function movableCell(cell: Cell | null | undefined): Cell | null {
  if (!cell) return null;
  if (isDraft(cell)) return cell;
  const copy = { ...cell };
  if (copy.ct && !isDraft(copy.ct)) copy.ct = { ...copy.ct };
  if (copy.ps && !isDraft(copy.ps)) copy.ps = { ...copy.ps };
  return copy;
}

/**
 * A row to put cells of the state before in, or in another place: those
 * cannot be written to, copies can.
 */
export function movableRow(cells: CellMatrix[number]) {
  return cells.map(movableCell);
}

/** Whether a cell is the same as another, or a copy made to be written to. */
export function isSameCell(a: any, b: any): boolean {
  if (a === b) return true;
  if (!a || !b || typeof a !== "object" || typeof b !== "object") return false;
  const keys = Object.keys(a);
  return (
    keys.length === Object.keys(b).length &&
    keys.every(
      (key) =>
        a[key] === b[key] ||
        ((key === "ct" || key === "ps") && isSameCell(a[key], b[key]))
    )
  );
}
