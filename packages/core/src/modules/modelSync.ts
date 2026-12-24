/**
 * Keeps the workbook's data models consistent across structural edits.
 *
 * Every structural change (rows/columns inserted or deleted, cells inserted
 * or deleted with a shift, cells moved by cut/paste or drag, sheets renamed
 * or deleted) goes through `adjustReferences` (refAdjust.ts), which rewrites
 * cell, data-validation, hyperlink and conditional-format formulas and then
 * runs every registered reference adjuster exactly once. This module
 * registers the adjusters of the other models:
 *
 * - defined names (names.ts `adjustNamesForChange`),
 * - tables and structured references (tables.ts `adjustTablesForChange`),
 * - charts: series ranges and positions (chart.ts `adjustChartsForChange`),
 * - sparklines: data references and location cells (sparkline.ts
 *   `adjustSparklinesForChange`),
 * - note boxes with an explicit position (`adjustNotesForChange` below),
 * - shapes and text boxes: their cell anchors (shapes.ts
 *   `adjustShapesForChange`),
 * - floating pictures (imageAnchor.ts),
 * - PivotTable sources and report positions (pivot.ts),
 * - What-If data tables and their input cells (dataTableMoves.ts).
 *
 * The data-validation rule anchors register their own adjuster
 * (dataVerification.ts). Cell-keyed data (merges, data-validation and
 * hyperlink keys, conditional-format ranges, filters, borders) is moved by
 * the operation itself (rowcol.ts, shiftCells.ts, moveCells.ts).
 *
 * Duplicating a sheet is not a reference change; `prepareDuplicatedSheet`
 * gives the copy's tables and charts their own identity instead.
 *
 * Modules performing structural changes import this module, so the
 * adjusters are registered before the first change.
 */
import _ from "lodash";
import { v4 as uuidv4 } from "uuid";
import type { Context } from "../context";
import type { Sheet } from "../types";
import { remapDuplicatedCharts, adjustChartsForChange } from "./chart";
import { adjustDataTablesForChange } from "./dataTableMoves";
import { peek } from "./dependencyGraph";
import { adjustImagesForChange } from "./imageAnchor";
import { lineAfter, oneByOne } from "./lineChanges";
import { adjustNamesForChange } from "./names";
import { adjustPivotTablesForChange } from "./pivot";
import {
  createSheetLookup,
  locateRangeForChange,
  parseRef,
  ReferenceAdjuster,
  ReferenceChange,
  registerReferenceAdjuster,
  rewriteFormula,
} from "./refAdjust";
import { columnLeftPx, insertedSizePx, rowTopPx } from "./sheetGeometry";
import { copyThreadedComment } from "./threadedComments";
import {
  adjustSparklinesForChange,
  remapDuplicatedSparklines,
} from "./sparkline";
import { installSparklineRenderer } from "./sparklineRender";
import { adjustShapesForChange } from "./shapes";
import {
  adjustTablesForChange,
  mapStructuredReferences,
  renameDuplicatedTables,
} from "./tables";

/**
 * Note boxes that were moved or resized by the user keep an explicit
 * position (`ps.left` / `ps.top`, sheet pixels at 100% zoom). When their
 * cell moves, the box moves by as much as the cell's top-right corner, so
 * it stays next to its cell as in Excel (the note itself travels with the
 * cell). Notes without an explicit position are placed from their cell.
 * Called before the cells move.
 */
export function adjustNotesForChange(ctx: Context, change: ReferenceChange) {
  if (change.type === "renameSheet" || change.type === "deleteSheet") return;
  const { sheetId } = change;
  const sheet = ctx.luckysheetfile?.find((s) => s.id === sheetId);
  const data = sheet?.data;
  if (!data) return;
  const rightEdge = (sid: string, c: number) => columnLeftPx(ctx, sid, c + 1);

  let rows: [number, number] = [0, data.length - 1];
  let cols: [number, number] = [0, (data[0]?.length ?? 0) - 1];
  if (change.type === "move") {
    rows = change.range.row;
    cols = change.range.column;
  }

  // how far the rows/columns after inserted or deleted ones move
  const shifts = _.once(() => {
    const lines: number[] = [];
    const sums: number[] = [0];
    const add = (line: number, size: number) => {
      lines.push(line);
      sums.push(sums[sums.length - 1] + size);
    };
    if (change.type === "insert") {
      oneByOne(change)
        .reverse()
        .forEach((one) => add(one.index, insertedSizePx(ctx, one)));
    } else if (change.type === "delete") {
      const edge = (i: number) =>
        change.axis === "row"
          ? rowTopPx(ctx, sheetId, i)
          : columnLeftPx(ctx, sheetId, i);
      oneByOne(change)
        .reverse()
        .forEach(({ start, end }) => add(end + 1, edge(start) - edge(end + 1)));
    }
    return { lines, sums };
  });
  const shiftOf = (line: number) => {
    const { lines, sums } = shifts();
    return sums[_.sortedLastIndex(lines, line)];
  };

  const latest = peek(data);
  for (let r = rows[0]; r <= rows[1]; r += 1) {
    const row = peek(latest[r]);
    if (!row) continue;
    for (let c = cols[0]; c <= cols[1]; c += 1) {
      if (row[c] == null) continue;
      const ps = peek(peek(row[c])!.ps);
      if (!ps || (ps.left == null && ps.top == null)) continue;
      let dx = 0;
      let dy = 0;
      if (change.type === "insert" || change.type === "delete") {
        if (change.type === "delete") {
          // (the note goes with its cell)
          const line = change.axis === "row" ? r : c;
          if (lineAfter(change, line) == null) continue;
        }
        if (change.axis === "row") dy = shiftOf(r);
        else dx = shiftOf(c);
      } else {
        const loc = locateRangeForChange(
          { row: [r, r], column: [c, c] },
          change,
          sheetId
        );
        if (!loc) continue;
        const [nr] = loc.range.row;
        const [nc] = loc.range.column;
        if (loc.sheetId === sheetId && nr === r && nc === c) continue;
        dy = rowTopPx(ctx, loc.sheetId, nr) - rowTopPx(ctx, sheetId, r);
        dx = rightEdge(loc.sheetId, nc) - rightEdge(sheetId, c);
      }
      if (!dx && !dy) continue;
      data[r][c]!.ps = {
        ...ps,
        left: ps.left == null ? ps.left : ps.left + dx,
        top: ps.top == null ? ps.top : ps.top + dy,
      };
    }
  }
}

const namesAdjuster: ReferenceAdjuster = (ctx, change, api) =>
  adjustNamesForChange(ctx, change, api);

const tablesAdjuster: ReferenceAdjuster = (ctx, change) =>
  adjustTablesForChange(ctx, change);

const chartsAdjuster: ReferenceAdjuster = (ctx, change) =>
  adjustChartsForChange(ctx, change);

const notesAdjuster: ReferenceAdjuster = (ctx, change) =>
  adjustNotesForChange(ctx, change);

const sparklinesAdjuster: ReferenceAdjuster = (ctx, change, api) =>
  adjustSparklinesForChange(ctx, change, api);
const shapesAdjuster: ReferenceAdjuster = (ctx, change) =>
  adjustShapesForChange(ctx, change);
const dataTablesAdjuster: ReferenceAdjuster = (ctx, change) =>
  adjustDataTablesForChange(ctx, change);
const imagesAdjuster: ReferenceAdjuster = (ctx, change) =>
  adjustImagesForChange(ctx, change);
const pivotsAdjuster: ReferenceAdjuster = (ctx, change, api) => {
  if (change.type === "renameSheet") return;
  adjustPivotTablesForChange(
    ctx,
    (range, sheetId) =>
      change.type === "deleteSheet"
        ? { range, sheetId }
        : api.locateRange(range, sheetId),
    change.type === "deleteSheet" ? change.sheetId : undefined
  );
};

/** Keys the model adjusters are registered under. */
export const MODEL_ADJUSTER_KEYS = [
  "model.tables",
  "model.names",
  "model.charts",
  "model.notes",
  "model.sparklines",
  "model.shapes",
  "model.images",
  "model.pivots",
  "model.dataTables",
] as const;

/**
 * Register the model adjusters (idempotent: registering again replaces
 * them). Tables run first: structured references to deleted tables are
 * turned into #REF! before names are rewritten.
 */
export function installModelAdjusters() {
  registerReferenceAdjuster("model.tables", tablesAdjuster);
  registerReferenceAdjuster("model.names", namesAdjuster);
  registerReferenceAdjuster("model.charts", chartsAdjuster);
  registerReferenceAdjuster("model.notes", notesAdjuster);
  registerReferenceAdjuster("model.sparklines", sparklinesAdjuster);
  installSparklineRenderer();
  registerReferenceAdjuster("model.shapes", shapesAdjuster);
  registerReferenceAdjuster("model.images", imagesAdjuster);
  registerReferenceAdjuster("model.pivots", pivotsAdjuster);
  registerReferenceAdjuster("model.dataTables", dataTablesAdjuster);
}

installModelAdjusters();

/**
 * Prepare the copy of a duplicated sheet before it is added to the
 * workbook, like Excel's "Move or Copy > Create a copy":
 *
 * - its tables get new unique names, and the copy's formulas that refer to
 *   them follow;
 * - workbook-scoped names that happened to be stored on the original stay
 *   there (they are not duplicated); sheet-scoped names are copied, pointing
 *   at the copy where they pointed at the original;
 * - data-validation and conditional-format formulas pointing at the
 *   original sheet point at the copy (cell formulas are handled by
 *   duplicateSheet);
 * - charts get new ids and plot the copied cells;
 * - threaded comments get new ids.
 * - sparkline groups get new ids and read the copied cells.
 */
export function prepareDuplicatedSheet(
  ctx: Context,
  source: Sheet,
  copy: Sheet
) {
  if (source.id == null || copy.id == null) return;
  const renames = renameDuplicatedTables(ctx, copy);
  const renameTables = (formula: string) =>
    renames.size === 0
      ? formula
      : mapStructuredReferences(formula, (tableName, content) => {
          if (tableName == null) return null;
          const next = renames.get(tableName.toUpperCase());
          if (!next) return null;
          return content == null ? next : `${next}[${content}]`;
        });
  // references to the original sheet now name the copy
  const retarget: ReferenceChange = {
    type: "renameSheet",
    sheetId: source.id,
    oldName: source.name,
    newName: copy.name,
    keepSpans: true,
  };
  const lookup = createSheetLookup(ctx.luckysheetfile, retarget);
  const rewrite = (formula: string) =>
    renameTables(rewriteFormula(formula, retarget, copy.id!, lookup));

  if (copy.definedNames?.length) {
    const local = copy.definedNames
      .filter((d) => d.local)
      .map((d) => {
        const refersTo = rewrite(d.refersTo);
        return refersTo === d.refersTo ? d : { ...d, refersTo };
      });
    if (local.length > 0) copy.definedNames = local;
    else delete copy.definedNames;
  }

  const dv = copy.dataVerification;
  if (dv) {
    Object.keys(dv).forEach((key) => {
      const item = dv[key];
      if (!item) return;
      (["value1", "value2"] as const).forEach((field) => {
        const v = item[field];
        if (typeof v !== "string" || !v) return;
        // formulas, and list sources given as a reference (Sheet1!A1:A5)
        const isSource =
          item.type === "dropdown" && field === "value1" && parseRef(v);
        if (v.startsWith("=") || isSource) item[field] = rewrite(v);
      });
    });
  }
  copy.luckysheet_conditionformat_save?.forEach((rule: any) => {
    if (!Array.isArray(rule?.conditionValue)) return;
    rule.conditionValue = rule.conditionValue.map((v: unknown) =>
      typeof v === "string" && v.startsWith("=") ? rewrite(v) : v
    );
  });

  if (copy.charts?.length) {
    copy.charts = remapDuplicatedCharts(copy.charts, source.id, copy.id);
  }
  if (copy.pivotTables?.length) {
    copy.pivotTables = copy.pivotTables.map((p) => ({ ...p, id: uuidv4() }));
  }
  // threaded comments are found by id: the copy's get their own
  if (copy.threadedComments?.length) {
    copy.threadedComments = copy.threadedComments.map((t) =>
      copyThreadedComment(t)
    );
  }
  if (copy.sparklineGroups?.length) {
    copy.sparklineGroups = remapDuplicatedSparklines(
      copy.sparklineGroups,
      rewrite
    );
  }
}
