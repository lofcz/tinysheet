import {
  cancelNormalSelected,
  clearEditMode,
  commitOpenEdit,
  getEditingSheetId,
  getSheetIndex,
  normalizeSelection,
} from "@lofcz/tinysheet-core";
import type {
  Context,
  GlobalCache,
  History,
  Op,
  Selection,
} from "@lofcz/tinysheet-core";
import _ from "lodash";

type Axis = "row" | "column";

/** Rows or columns another editor inserted or deleted: `count` at `at`. */
type Shift = {
  id: string;
  axis: Axis;
  at: number;
  count: number;
  insert: boolean;
};

function shiftOf(ctx: Context, op: Op): Shift | null {
  const { value } = op;
  if (op.op === "insertRowCol") {
    return {
      id: value.id || ctx.currentSheetId,
      axis: value.type,
      at: value.direction === "lefttop" ? value.index : value.index + 1,
      count: Math.floor(value.count),
      insert: true,
    };
  }
  return {
    id: value.id || ctx.currentSheetId,
    axis: value.type,
    at: value.start,
    count: value.end - value.start + 1,
    insert: false,
  };
}

/** Where row (column) `index` is now, null when it was deleted. */
function moved(index: number, { at, count, insert }: Shift) {
  if (index < at) return index;
  if (insert) return index + count;
  return index < at + count ? null : index - count;
}

/** The range as Excel keeps it: cells inserted into it widen it. */
function movedSpan([from, to]: number[], shift: Shift, size: number) {
  const { at, count, insert } = shift;
  let start: number;
  let end: number;
  if (insert) {
    start = from < at ? from : from + count;
    end = to < at ? to : to + count;
  } else {
    start = from < at ? from : Math.max(at, from - count);
    end = to < at ? to : Math.max(at - 1, to - count);
  }
  start = _.clamp(start, 0, size - 1);
  return [start, _.clamp(end, start, size - 1)];
}

function movedSelection(
  selections: Selection[],
  shift: Shift,
  size: number
): Selection[] {
  const { axis } = shift;
  const focus = axis === "row" ? "row_focus" : "column_focus";
  return selections.map((selection) => {
    const span = movedSpan(selection[axis], shift, size);
    const active = moved(selection[focus] ?? selection[axis][0], shift);
    return {
      ...selection,
      [axis]: span,
      [focus]: _.clamp(active ?? span[0], span[0], span[1]),
    };
  });
}

function sizeOf(ctx: Context, { id, axis }: Shift) {
  const index = getSheetIndex(ctx, id);
  const data = index == null ? undefined : ctx.luckysheetfile[index].data;
  return (axis === "row" ? data?.length : data?.[0]?.length) ?? 0;
}

/** Leaves the cell being edited without entering anything. */
function dropOpenEdit(ctx: Context) {
  cancelNormalSelected(ctx);
  clearEditMode(ctx);
  ctx.formulaEditOrigin = undefined;
}

function holdsFormula(value: any): boolean {
  if (value == null || typeof value !== "object") return false;
  if (typeof value.f === "string") return true;
  return Object.values(value).some(holdsFormula);
}

/** Whether a step added or deleted sheets: older steps count them anew. */
const changesSheets = ({ patches }: History) =>
  patches.some(({ path }) => path[0] === "luckysheetfile" && path.length <= 2);

/**
 * The undo steps hold the places cells had before the rows or columns moved:
 * those that would write to other cells, or bring back formulas that refer to
 * others, are forgotten (with the steps they are undone together with).
 */
function forgetMovedSteps(cache: GlobalCache, sheetIndex: number) {
  if ([...cache.undoList, ...cache.redoList].some(changesSheets)) {
    cache.undoList = [];
    cache.redoList = [];
    return;
  }
  const stale = ({ patches, inversePatches }: History) =>
    [...patches, ...inversePatches].some(
      ({ path, value }) =>
        path[1] === sheetIndex ||
        path[path.length - 1] === "f" ||
        holdsFormula(value)
    );
  const keep = (list: History[]) => {
    const groups = new Set<number>();
    const kept = list.filter((step) => {
      if (!stale(step)) return true;
      if (step.group != null) groups.add(step.group);
      return false;
    });
    return kept.filter((step) => step.group == null || !groups.has(step.group));
  };
  cache.undoList = keep(cache.undoList);
  cache.redoList = keep(cache.redoList);
}

const cellAfter = ({ r, c }: { r: number; c: number }, shift: Shift) => {
  const at = moved(shift.axis === "row" ? r : c, shift);
  if (at == null) return null;
  return shift.axis === "row" ? { r: at, c } : { r, c: at };
};

/** The comment and the link being written stay with their cell. */
function moveOpenCards(ctx: Context, shift: Shift) {
  const comment = ctx.threadedCommentCard;
  if (comment?.sheetId === shift.id) {
    const cell = cellAfter(comment, shift);
    ctx.threadedCommentCard = cell ? { ...comment, ...cell } : null;
  }
  const link = ctx.linkCard;
  if (link) {
    const cell = link.isEditing ? cellAfter(link, shift) : null;
    // (`rc` names the card: it stays, with what was typed into it)
    if (cell) Object.assign(link, cell);
    else ctx.linkCard = undefined;
  }
}

/**
 * Where the cells of a sheet are after the changes of rows and columns in
 * `ops`, null for those that were deleted.
 */
export function cellsAfter(ctx: Context, ops: Op[]) {
  const shifts = ops
    .filter(({ op }) => op === "insertRowCol" || op === "deleteRowCol")
    .map((op) => shiftOf(ctx, op)!);
  return shifts.length === 0
    ? null
    : (sheetId: string, r: number, c: number) =>
        shifts.reduce<{ r: number; c: number } | null>(
          (cell, shift) =>
            cell && shift.id === sheetId ? cellAfter(cell, shift) : cell,
          { r, c }
        );
}

/**
 * Rows or columns inserted or deleted by another editor (`change` makes the
 * change): the selection and the cell being edited stay with their cells.
 */
export function followRowColChange(
  ctx: Context,
  cache: GlobalCache,
  op: Op,
  change: () => void
) {
  const shift = shiftOf(ctx, op);
  const size = shift ? sizeOf(ctx, shift) : 0;
  const shown = shift?.id === ctx.currentSheetId;
  const record = shift ? ctx.sheetScrollRecord?.[shift.id] : undefined;
  const selections: Selection[] | undefined = _.cloneDeep(
    shown ? ctx.luckysheet_select_save : record?.luckysheet_select_save
  );
  change();
  if (!shift) return;
  const sizeNow = sizeOf(ctx, shift);
  if (sizeNow === size) return;

  forgetMovedSteps(cache, getSheetIndex(ctx, shift.id)!);
  if (shown) moveOpenCards(ctx, shift);
  if (selections?.length) {
    const next = movedSelection(selections, shift, sizeNow);
    if (shown) ctx.luckysheet_select_save = normalizeSelection(ctx, next);
    else record.luckysheet_select_save = next;
  }

  if (
    ctx.luckysheetCellUpdate.length === 0 ||
    getEditingSheetId(ctx) !== shift.id
  )
    return;
  const cell = [...ctx.luckysheetCellUpdate] as [number, number];
  const axis = shift.axis === "row" ? 0 : 1;
  const index = moved(cell[axis], shift);
  if (index == null) {
    dropOpenEdit(ctx);
  } else if (index !== cell[axis]) {
    cell[axis] = index;
    ctx.luckysheetCellUpdate = cell;
    if (ctx.editState) ctx.editState.cell = cell;
    // the editor keeps the text typed so far
    cache.doNotUpdateCell = true;
  }
}

/** The sheet of the cell being edited is gone: the entry has no place. */
export function leaveDeletedSheet(ctx: Context, sheetId: string) {
  if (
    ctx.luckysheetCellUpdate.length > 0 &&
    getEditingSheetId(ctx) === sheetId
  ) {
    dropOpenEdit(ctx);
  }
}

/** Whether `ops` hide the sheet of the cell being edited. */
export function commitBeforeHide(ctx: Context, ops: Op[]) {
  if (
    ops.some(
      ({ id, path, value }) =>
        path[0] === "hide" && value === 1 && id === getEditingSheetId(ctx)
    )
  ) {
    commitOpenEdit(ctx);
  }
}
