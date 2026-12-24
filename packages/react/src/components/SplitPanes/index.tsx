import {
  getSheetIndex,
  isWheelOverPopup,
  locale,
  scrollSplitPane,
  setSplitPosition,
} from "@lofcz/tinysheet-core";
import _ from "lodash";
import React, {
  useCallback,
  useContext,
  useEffect,
  useRef,
  useState,
} from "react";
import WorkbookContext from "../../context";
import { trackPointerDrag } from "../../hooks/pointerDrag";
import "./index.css";

const BAR = 6;

/**
 * The row / column whose far edge is nearest `pos`: a split bar snaps to
 * the nearest boundary (Excel), so a click on the bar leaves it there.
 */
function nearestEdge(edges: number[], pos: number) {
  const i = _.sortedIndex(edges, pos);
  if (i >= edges.length) return edges.length - 1;
  if (i > 0 && pos - edges[i - 1] < edges[i] - pos) return i - 1;
  return i;
}

/**
 * Split panes (View > Split): draggable split bars over the sheet, and
 * wheel scrolling of the top / left panes (the bottom-right pane scrolls
 * with the sheet's scrollbars). Dragging a bar to the headers removes it.
 */
const SplitPanes: React.FC = () => {
  const { context, setContext, refs } = useContext(WorkbookContext);
  const { freezen } = locale(context);
  const [drag, setDrag] = useState<{
    axis: "row" | "column";
    pos: number;
  } | null>(null);

  const idx = getSheetIndex(context, context.currentSheetId);
  const frozen = idx == null ? undefined : context.luckysheetfile[idx]?.frozen;
  const split = frozen?.split ? frozen : undefined;
  const hasRows =
    !!split && (split.type === "rangeRow" || split.type === "rangeBoth");
  const hasCols =
    !!split && (split.type === "rangeColumn" || split.type === "rangeBoth");
  const rows = context.visibledatarow;
  const cols = context.visibledatacolumn;

  // pane sizes in px (without headers)
  const paneHeight = hasRows
    ? (rows[split!.range?.row_focus ?? 0] ?? 0) -
      ((split!.top ?? 0) > 0 ? (rows[(split!.top ?? 0) - 1] ?? 0) : 0)
    : 0;
  const paneWidth = hasCols
    ? (cols[split!.range?.column_focus ?? 0] ?? 0) -
      ((split!.left ?? 0) > 0 ? (cols[(split!.left ?? 0) - 1] ?? 0) : 0)
    : 0;

  const readOnly = context.allowEdit === false;
  const zoom = context.zoomRatio || 1;
  const rowPx = (context.defaultrowlen + 1) * zoom;
  const colPx = (context.defaultcollen + 1) * zoom;
  /** What a wheel left over that is no whole row / column yet (px). */
  const wheelRest = useRef({ row: 0, column: 0 });
  const stopDrag = useRef<(() => void) | null>(null);
  useEffect(() => () => stopDrag.current?.(), []);

  // wheel over the top / left pane scrolls that pane only
  useEffect(() => {
    const area = refs.cellArea.current;
    if (!area || !split) return undefined;
    const onWheel = (e: WheelEvent) => {
      // Ctrl+wheel zooms the sheet
      if (e.ctrlKey || isWheelOverPopup(e, area)) return;
      const rect = area.getBoundingClientRect();
      const x = e.clientX - rect.left;
      const y = e.clientY - rect.top;
      const inTop = hasRows && y < paneHeight;
      const inLeft = hasCols && x < paneWidth;
      if (!inTop && !inLeft) return;
      const horizontal = e.shiftKey || Math.abs(e.deltaX) > Math.abs(e.deltaY);
      const delta = horizontal ? e.deltaX || e.deltaY : e.deltaY;
      if (horizontal && !inLeft) return;
      if (!horizontal && !inTop) return;
      e.preventDefault();
      e.stopPropagation();
      const axis = horizontal ? "column" : "row";
      const size = horizontal ? colPx : rowPx;
      let rest = wheelRest.current[axis];
      if (Math.sign(rest) !== Math.sign(delta)) rest = 0;
      if (e.deltaMode === 0) rest += delta / size;
      else if (e.deltaMode === 1) rest += delta;
      else rest += Math.sign(delta) * 10;
      const steps = Math.trunc(rest);
      wheelRest.current[axis] = rest - steps;
      if (steps === 0) return;
      setContext(
        (ctx) => {
          scrollSplitPane(ctx, axis, steps);
        },
        { noHistory: true }
      );
    };
    area.addEventListener("wheel", onWheel, { passive: false });
    return () => area.removeEventListener("wheel", onWheel);
  }, [
    colPx,
    rowPx,
    hasCols,
    hasRows,
    paneHeight,
    paneWidth,
    refs.cellArea,
    setContext,
    split,
  ]);

  const startDrag = useCallback(
    (axis: "row" | "column", e: React.MouseEvent) => {
      if (e.button !== 0 || readOnly) return;
      e.preventDefault();
      e.stopPropagation();
      const overlay = (e.currentTarget as HTMLElement).parentElement;
      if (!overlay) return;
      const rect = overlay.getBoundingClientRect();
      const posOf = (ev: MouseEvent | React.MouseEvent) =>
        axis === "row" ? ev.clientY - rect.top : ev.clientX - rect.left;
      setDrag({ axis, pos: posOf(e) });
      const onMove = (ev: MouseEvent) => setDrag({ axis, pos: posOf(ev) });
      // the keyboard goes back to the grid (Excel)
      const focusGrid = () =>
        refs.cellInput.current?.focus({ preventScroll: true });
      const onUp = (ev: MouseEvent) => {
        setDrag(null);
        focusGrid();
        const pos = posOf(ev);
        setContext((ctx) => {
          const i = getSheetIndex(ctx, ctx.currentSheetId);
          const f = i == null ? undefined : ctx.luckysheetfile[i]?.frozen;
          if (!f?.split) return;
          if (axis === "row") {
            const inPane = pos - ctx.columnHeaderHeight;
            if (inPane < 8) {
              setSplitPosition(ctx, "row", null);
              return;
            }
            const offset =
              (f.top ?? 0) > 0 ? ctx.visibledatarow[f.top! - 1] : 0;
            const r = nearestEdge(ctx.visibledatarow, offset + inPane);
            setSplitPosition(ctx, "row", Math.max(0, r));
          } else {
            const inPane = pos - ctx.rowHeaderWidth;
            if (inPane < 8) {
              setSplitPosition(ctx, "column", null);
              return;
            }
            const offset =
              (f.left ?? 0) > 0 ? ctx.visibledatacolumn[f.left! - 1] : 0;
            const c = nearestEdge(ctx.visibledatacolumn, offset + inPane);
            setSplitPosition(ctx, "column", Math.max(0, c));
          }
        });
      };
      // Esc: the split stays where it was
      stopDrag.current = trackPointerDrag(e, {
        onMove,
        onEnd: onUp,
        onCancel: () => {
          setDrag(null);
          focusGrid();
        },
      });
    },
    [readOnly, refs.cellInput, setContext]
  );

  if (!split) return null;

  return (
    <>
      {hasRows && (
        // eslint-disable-next-line jsx-a11y/no-noninteractive-element-interactions
        <div
          className="fortune-split-bar fortune-split-bar-h"
          role="separator"
          aria-orientation="horizontal"
          aria-label={freezen.splitPanes}
          style={{ top: context.columnHeaderHeight + paneHeight - BAR / 2 }}
          onMouseDown={(e) => startDrag("row", e)}
        />
      )}
      {hasCols && (
        // eslint-disable-next-line jsx-a11y/no-noninteractive-element-interactions
        <div
          className="fortune-split-bar fortune-split-bar-v"
          role="separator"
          aria-orientation="vertical"
          aria-label={freezen.splitPanes}
          style={{ left: context.rowHeaderWidth + paneWidth - BAR / 2 }}
          onMouseDown={(e) => startDrag("column", e)}
        />
      )}
      {drag && (
        <div
          className={`fortune-split-ghost fortune-split-ghost-${
            drag.axis === "row" ? "h" : "v"
          }`}
          style={
            drag.axis === "row"
              ? { top: drag.pos - BAR / 2 }
              : { left: drag.pos - BAR / 2 }
          }
        />
      )}
    </>
  );
};

export default SplitPanes;
