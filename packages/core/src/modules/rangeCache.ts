import { RangeFold, shareRange } from "@lofcz/tinysheet-formula-parser";
import { COL_STRIDE } from "./dependencyGraph";

/**
 * Ranges read during one recalculation, so that formula after formula over
 * the same cells (=A2/SUM(A:A), =COUNTIF(A$1:A$999,A2), =SUM(A$1:A2) down a
 * column) does not read them again.
 *
 * - The values of a range asked for a second time are kept and handed out as
 *   one array; the parser keeps the results of functions with it.
 * - The basic aggregates (sum, count, min, max...) of ranges with the same
 *   first cell and columns are one fold that grows row by row, with
 *   checkpoints for ranges that end earlier.
 *
 * Sheet data is not written during a recalculation: results go to the
 * overlay of the formula cache, which reports each cell to `written`. Every
 * write has a number, kept per column and block of rows; what was read
 * before the last write to its cells is read again, and a fold goes back to
 * the checkpoint before that block.
 */

/** Rows of one column whose last write is remembered together. */
const BLOCK_ROWS = 256;
/** Rows between the checkpoints of a fold. */
const CHECKPOINT_ROWS = 64;
/** Smaller ranges are as quick to read as to look up. */
const MIN_CELLS = 16;
/** Cells kept at most, over all ranges. */
const MAX_KEPT_CELLS = 4_000_000;
const MAX_ENTRIES = 50_000;

export type CellRect = {
  id: string;
  r1: number;
  c1: number;
  r2: number;
  c2: number;
};

type SheetWrites = {
  last: number;
  columns: Map<number, number>;
  blocks: Map<number, number>;
};

type KeptRange = { readAt: number; values: unknown[][] | null };

type KeptFold = {
  readAt: number;
  /** rows added to `fold`, from the first one */
  rows: number;
  fold: RangeFold;
  /** the fold after every CHECKPOINT_ROWS rows */
  checkpoints: RangeFold[];
};

export class RangeCache {
  private clock = 0;

  private writes = new Map<string, SheetWrites>();

  private ranges = new Map<string, KeptRange>();

  private folds = new Map<string, KeptFold>();

  private keptCells = 0;

  clear() {
    this.clock = 0;
    this.writes.clear();
    this.dropRanges();
    this.folds.clear();
  }

  private dropRanges() {
    this.ranges.clear();
    this.keptCells = 0;
  }

  /** A cell got a new value. */
  written(id: string, r: number, c: number) {
    if (this.ranges.size === 0 && this.folds.size === 0) return;
    this.clock += 1;
    let sheet = this.writes.get(id);
    if (!sheet) {
      sheet = { last: 0, columns: new Map(), blocks: new Map() };
      this.writes.set(id, sheet);
    }
    sheet.last = this.clock;
    sheet.columns.set(c, this.clock);
    sheet.blocks.set(Math.floor(r / BLOCK_ROWS) * COL_STRIDE + c, this.clock);
  }

  /** The first row of `rect` that may have changed after `since`, or -1. */
  private changedRow(rect: CellRect, since: number) {
    const sheet = this.writes.get(rect.id);
    if (!sheet || sheet.last <= since) return -1;
    let first = -1;
    for (let c = rect.c1; c <= rect.c2; c += 1) {
      if ((sheet.columns.get(c) ?? 0) > since) {
        const end = first < 0 ? rect.r2 : first - 1;
        for (
          let b = Math.floor(rect.r1 / BLOCK_ROWS);
          b * BLOCK_ROWS <= end;
          b += 1
        ) {
          if ((sheet.blocks.get(b * COL_STRIDE + c) ?? 0) > since) {
            first = Math.max(b * BLOCK_ROWS, rect.r1);
            break;
          }
        }
      }
    }
    return first;
  }

  /** The values of `rect`, read with `read` unless they are known. */
  values(rect: CellRect, read: () => unknown[][]) {
    const { id, r1, c1, r2, c2 } = rect;
    const cells = (r2 - r1 + 1) * (c2 - c1 + 1);
    if (cells < MIN_CELLS) return read();
    const key = `${r1},${c1},${r2},${c2},${id}`;
    const kept = this.ranges.get(key);
    if (kept && this.changedRow(rect, kept.readAt) < 0) {
      if (kept.values) return kept.values;
      // the second time: worth keeping
      if (this.keptCells + cells > MAX_KEPT_CELLS) this.dropRanges();
      const values = shareRange(read());
      this.ranges.set(key, { readAt: this.clock, values });
      this.keptCells += cells;
      return values;
    }
    if (kept?.values) this.keptCells -= cells;
    if (this.ranges.size >= MAX_ENTRIES) this.dropRanges();
    this.ranges.set(key, { readAt: this.clock, values: null });
    return read();
  }

  /**
   * The aggregates of `rect`, whose cells `cell` reads; null when they
   * cannot be had this way.
   */
  fold(rect: CellRect, cell: (r: number, c: number) => unknown) {
    const { id, r1, c1, r2, c2 } = rect;
    const key = `${r1},${c1},${c2},${id}`;
    let kept = this.folds.get(key);
    if (!kept) {
      if (this.folds.size >= MAX_ENTRIES) this.folds.clear();
      kept = { readAt: 0, rows: 0, fold: new RangeFold(), checkpoints: [] };
      this.folds.set(key, kept);
    }
    const goBackTo = (rows: number) => {
      const at = Math.floor(rows / CHECKPOINT_ROWS);
      kept.checkpoints.length = at;
      kept.fold = new RangeFold(kept.checkpoints[at - 1]);
      kept.rows = at * CHECKPOINT_ROWS;
    };
    if (kept.rows > 0) {
      const changed = this.changedRow(
        { ...rect, r2: r1 + kept.rows - 1 },
        kept.readAt
      );
      if (changed >= 0) goBackTo(changed - r1);
    }
    kept.readAt = this.clock;

    const add = (fold: RangeFold, r: number) => {
      for (let c = c1; c <= c2; c += 1) {
        if (!fold.add(cell(r, c))) return false;
      }
      return true;
    };
    const wanted = r2 - r1 + 1;
    if (wanted < kept.rows) {
      const at = Math.floor(wanted / CHECKPOINT_ROWS);
      const fold = new RangeFold(kept.checkpoints[at - 1]);
      for (let r = r1 + at * CHECKPOINT_ROWS; r <= r2; r += 1) {
        if (!add(fold, r)) return null;
      }
      return fold;
    }
    while (kept.rows < wanted) {
      if (!add(kept.fold, r1 + kept.rows)) {
        this.folds.delete(key);
        return null;
      }
      kept.rows += 1;
      if (kept.rows % CHECKPOINT_ROWS === 0) {
        kept.checkpoints.push(new RangeFold(kept.fold));
      }
    }
    return kept.fold;
  }
}
