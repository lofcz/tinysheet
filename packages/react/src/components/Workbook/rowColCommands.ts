import {
  api,
  canDeleteSpans,
  canInsertSpans,
  deleteRowCol,
  editGroupedSheets,
  getFlowdata,
  getGroupedSheetIds,
  getSheetIndex,
  insertRowCol,
  normalizeSelection,
  setFormulaCellInfoMap,
  spansToDelete,
  withUndoGroup,
} from "@lofcz/tinysheet-core";
import type { Context, GlobalCache, Sheet } from "@lofcz/tinysheet-core";
import _ from "lodash";
import type { SetContextOptions } from "../../context";

type Span = [number, number];

export type RowColCommand = {
  mode: "insert" | "delete";
  type: "row" | "column";
  /** the selected rows or columns; as many are inserted */
  spans: number[][];
  /** where they are inserted: before each span, or after its first line */
  direction?: "lefttop" | "rightbottom";
};

type Step = Pick<SetContextOptions, "insertRowColOp" | "deleteRowColOp">;

/** Rows and columns of a sheet, also of one not shown yet. */
function sizeOf(ctx: Context, sheet: Sheet) {
  if (sheet.data?.length) return [sheet.data.length, sheet.data[0].length];
  const last = (key: "r" | "c") =>
    (_.maxBy(sheet.celldata, key)?.[key] ?? -1) + 1;
  const sized = !!sheet.row && !!sheet.column;
  return [
    Math.max(last("r"), sized ? sheet.row! : ctx.defaultrowNum),
    Math.max(last("c"), sized ? sheet.column! : ctx.defaultcolumnNum),
  ];
}

/** What the command does on one sheet, from the end of the sheet. */
function stepsOf(ctx: Context, id: string, command: RowColCommand) {
  const { mode, type, direction = "lefttop" } = command;
  const sheet = ctx.luckysheetfile[getSheetIndex(ctx, id)!];
  const size = sizeOf(ctx, sheet)[type === "row" ? 0 : 1];
  const inside = command.spans.filter(([start]) => start < size);
  if (mode === "insert") {
    const spans = inside
      .map(([start, end]): Span => [start, end])
      .sort((a, b) => b[0] - a[0]);
    const steps = spans.map(([index, end]): Step => ({
      insertRowColOp: { type, index, count: end - index + 1, direction, id },
    }));
    return { spans, steps };
  }
  const spans = spansToDelete(
    ctx,
    type,
    inside.map(([start, end]) => [start, Math.min(end, size - 1)]),
    id
  );
  const steps = spans.map(([start, end]): Step => ({
    deleteRowColOp: { type, start, end, id },
  }));
  if (
    id !== ctx.currentSheetId &&
    _.sumBy(spans, ([start, end]) => end - start + 1) >= size
  ) {
    // a shorter sheet of the group loses all it has: a blank line stays
    steps.unshift({
      insertRowColOp: {
        type,
        index: size - 1,
        count: 1,
        direction: "rightbottom",
        id,
      },
    });
  }
  return { spans, steps };
}

/** Selects the new lines, or those now in the place of the deleted (Excel). */
function selectLines(ctx: Context, { mode, type, ...command }: RowColCommand) {
  const data = getFlowdata(ctx);
  if (!data?.length || (mode === "insert" && command.spans.length > 1)) return;
  const size = [data.length, data[0].length];
  const own = type === "row" ? 0 : 1;
  const shift = command.direction === "rightbottom" ? 1 : 0;
  const lines = command.spans.map((span) =>
    span.map((line) => Math.min(line + shift, size[own] - 1))
  );
  const across = [0, size[1 - own] - 1];
  ctx.luckysheet_select_save = normalizeSelection(
    ctx,
    lines.map((line) => ({
      row: type === "row" ? line : across,
      column: type === "row" ? across : line,
      row_focus: type === "row" ? line[0] : 0,
      column_focus: type === "row" ? 0 : line[0],
      ...(type === "row" ? { row_select: true } : { column_select: true }),
    }))
  );
}

/**
 * Inserts or deletes entire rows or columns, on every sheet of a group
 * (Excel), as one undo step. Every step is an operation of its own, for the
 * other editors. A sheet changes at all spans or, where its protection or
 * read-only cells refuse one, at none; what the active sheet refuses is not
 * done on the others. Rows that the filter of a sheet hides are not deleted.
 */
export function runRowColCommand(
  setContext: (
    recipe: (ctx: Context) => void,
    options?: SetContextOptions
  ) => void,
  globalCache: GlobalCache,
  context: Context,
  command: RowColCommand,
  /** a key of the reason, or the text of the error */
  onRefused: (error: string) => void = () => {}
) {
  const { type, mode } = command;
  const active = context.currentSheetId;
  const sheets = [active, ..._.without(getGroupedSheetIds(context), active)]
    .map((id) => context.luckysheetfile[getSheetIndex(context, id)!])
    .filter((sheet) => sheet && !sheet.chartSheet);

  if (sheets.some((sheet) => _.isEmpty(sheet.data))) {
    // sheets not shown yet hold their cells as `celldata`
    setContext(
      (ctx) =>
        sheets.forEach(({ id }) => {
          const index = getSheetIndex(ctx, id!);
          const sheet = index == null ? null : ctx.luckysheetfile[index];
          if (!sheet || !_.isEmpty(sheet.data)) return;
          const { calcChain } = sheet;
          const data = api.initSheetData(ctx, index!, sheet);
          setFormulaCellInfoMap(ctx, calcChain, data ?? undefined);
        }),
      { noHistory: true }
    );
  }

  const can = mode === "delete" ? canDeleteSpans : canInsertSpans;
  let refusedByActive = false;
  const attempt = (change: () => boolean) => {
    try {
      return change();
    } catch (e: any) {
      onRefused(e?.message || "error");
      return false;
    }
  };
  withUndoGroup(globalCache, () =>
    sheets.forEach((sheet) => {
      const id = sheet.id!;
      const { spans, steps } = stepsOf(context, id, command);
      let allowed = false;
      steps.forEach((step, i) =>
        setContext(
          (ctx) => {
            // formulas that follow the moved cells are no entries
            editGroupedSheets(ctx);
            if (i === 0) {
              allowed =
                !refusedByActive && attempt(() => can(ctx, type, spans, id));
              if (id === active) refusedByActive = !allowed;
            }
            if (!allowed) return;
            attempt(() => {
              if (step.insertRowColOp) insertRowCol(ctx, step.insertRowColOp);
              else deleteRowCol(ctx, step.deleteRowColOp!);
              if (id === active && i === steps.length - 1)
                selectLines(ctx, command);
              return true;
            });
          },
          { ...step }
        )
      );
    })
  );
}
