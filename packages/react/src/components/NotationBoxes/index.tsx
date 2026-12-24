import React, { useContext, useEffect, useRef } from "react";
import {
  canEditNotes,
  CellMatrix,
  commitOpenEdit,
  Context,
  forEachChangedRow,
  sourceCommentRows,
  getFlowdata,
  isComposingKey,
  israngeseleciton,
  notePlainText,
  onCommentBoxMoveStart,
  onCommentBoxResizeStart,
  removeEditingComment,
  setEditingComment,
  showComments,
} from "@lofcz/tinysheet-core";
import _ from "lodash";
import ContentEditable from "../SheetOverlay/ContentEditable";
import { frozenOffset } from "../SheetOverlay/frozenOffset";
import WorkbookContext from "../../context";
import "./index.css";

const NO_COLS: number[] = [];

const isLaidOut = (
  ctx: Pick<Context, "visibledatarow" | "visibledatacolumn">,
  r: number,
  c: number
) => r < ctx.visibledatarow.length && c < ctx.visibledatacolumn.length;

const NotationBoxes: React.FC = () => {
  const { context, setContext, refs } = useContext(WorkbookContext);
  const flowdata = getFlowdata(context);
  const editable = canEditNotes(context);

  // Columns of shown comments per row (rows without any are left out). Rows
  // are immutable (immer), so after an edit only rows whose identity changed
  // are rescanned, not every cell; for chunked (large) sheets only the rows
  // of changed chunks are even looked at.
  const shownByRow = useRef(new WeakMap<object, number[]>());
  const lastScan = useRef<{
    data: CellMatrix;
    shown: Map<number, number[]>;
  } | null>(null);
  const waiting = useRef<{ r: number; c: number }[]>([]);
  const hasCommentBoxes = (context.commentBoxes?.length ?? 0) > 0;
  const hasCommentBoxesRef = useRef(hasCommentBoxes);
  hasCommentBoxesRef.current = hasCommentBoxes;
  useEffect(() => {
    if (flowdata) {
      const cache = shownByRow.current;
      const colsOf = (i: number) => {
        const row = flowdata[i];
        if (!row) return NO_COLS;
        let cols = cache.get(row);
        if (cols === undefined) {
          cols = NO_COLS;
          for (let j = 0; j < row.length; j += 1) {
            if (row[j]?.ps?.isShow) {
              if (cols === NO_COLS) cols = [];
              cols.push(j);
            }
          }
          cache.set(row, cols);
        }
        return cols;
      };
      const last = lastScan.current;
      let shown: Map<number, number[]> | null = null;
      if (last) {
        let next: Map<number, number[]> | null = null;
        const compared = forEachChangedRow(last.data, flowdata, (i) => {
          if (!next) next = new Map(last.shown);
          const cols = colsOf(i);
          if (cols.length > 0) next.set(i, cols);
          else next.delete(i);
        });
        if (compared) shown = next ?? last.shown;
      }
      if (!shown) {
        shown = new Map();
        const candidates = sourceCommentRows(flowdata);
        const count = candidates?.length ?? flowdata.length;
        for (let n = 0; n < count; n += 1) {
          const i = candidates ? candidates[n] : n;
          const cols = colsOf(i);
          if (cols.length > 0) shown.set(i, cols);
        }
      }
      lastScan.current = { data: flowdata, shown };
      const psShownCells: { r: number; c: number }[] = [];
      Array.from(shown.keys())
        .sort((a, b) => a - b)
        .forEach((r) => {
          shown!.get(r)!.forEach((c) => psShownCells.push({ r, c }));
        });
      // nothing shown and nothing to clear: skip the extra context update
      if (psShownCells.length === 0 && !hasCommentBoxesRef.current) return;
      setContext((ctx) => {
        // a sheet just shown gets its sizes a moment later (see below)
        const [now, later] = _.partition(psShownCells, ({ r, c }) =>
          isLaidOut(ctx, r, c)
        );
        waiting.current = later;
        showComments(ctx, now);
      });
    }
  }, [flowdata, setContext]);

  // shown notes stay with their cells when sizes or the zoom change
  const { visibledatarow, visibledatacolumn } = context;
  useEffect(() => {
    const waited = waiting.current;
    if (!hasCommentBoxesRef.current && waited.length === 0) return;
    const geometry = { visibledatarow, visibledatacolumn };
    waiting.current = waited.filter(({ r, c }) => !isLaidOut(geometry, r, c));
    setContext(
      (ctx) =>
        showComments(
          ctx,
          _.uniqBy(
            [...(ctx.commentBoxes ?? []), ...waited],
            ({ r, c }) => `${r}_${c}`
          )
            .filter(({ r, c }) => isLaidOut(ctx, r, c))
            .map(({ r, c }) => ({ r, c }))
        ),
      { noHistory: true }
    );
  }, [visibledatarow, visibledatacolumn, setContext]);

  /** While a formula waits for a reference, notes cannot be picked. */
  const picksReference = (ctx: Context) =>
    ctx.luckysheetCellUpdate.length > 0 && israngeseleciton(ctx);
  const editNote = (r: number, c: number) =>
    setContext((draftContext) => {
      commitOpenEdit(draftContext);
      const data = getFlowdata(draftContext);
      if (data) setEditingComment(draftContext, data, r, c);
    });

  return (
    <div id="luckysheet-postil-showBoxs">
      {_.concat(
        context.commentBoxes?.filter(
          (v) => v?.rc !== context.editingCommentBox?.rc
        ),
        [context.editingCommentBox, context.hoveredCommentBox]
      ).map((commentBox) => {
        if (!commentBox) return null;
        const { r, c, rc, left, top, width, height, value, autoFocus, size } =
          commentBox;
        const isEditing = context.editingCommentBox?.rc === rc;
        const commentId = `comment-box-${rc}`;
        return (
          <div
            key={rc}
            style={{
              position: "absolute",
              ...frozenOffset(
                context,
                refs.globalCache.freezen?.[context.currentSheetId],
                r,
                c
              ),
            }}
          >
            <canvas
              id={`arrowCanvas-${rc}`}
              className="arrowCanvas"
              width={size.width}
              height={size.height}
              style={{
                position: "absolute",
                left: size.left,
                top: size.top,
                zIndex: 100,
                pointerEvents: "none",
              }}
            />
            <div
              id={commentId}
              className={`luckysheet-postil-show-main fortune-note-box${
                isEditing ? " fortune-note-box-editing" : ""
              }`}
              style={{
                width,
                height,
                left,
                top,
                zIndex: isEditing ? 200 : 100,
              }}
              onMouseDown={(e) => {
                if (e.button !== 0) {
                  e.stopPropagation();
                  return;
                }
                if (picksReference(context)) {
                  e.preventDefault();
                  e.stopPropagation();
                  return;
                }
                const { nativeEvent } = e;
                // a move from the border: no text selection, no native
                // drag of a selection (which would swallow the moves and
                // Esc); a press in the text places the caret as usual
                if (
                  !(e.target as HTMLElement).closest?.(".fortune-note-editor")
                ) {
                  e.preventDefault();
                }
                editNote(r, c);
                onCommentBoxMoveStart(
                  context,
                  refs.globalCache,
                  nativeEvent,
                  { r, c, rc },
                  commentId
                );
                e.stopPropagation();
              }}
            >
              <div className="luckysheet-postil-dialog-move">
                {["t", "r", "b", "l"].map((v) => (
                  <div
                    key={v}
                    className={`luckysheet-postil-dialog-move-item luckysheet-postil-dialog-move-item-${v}`}
                    data-type={v}
                  />
                ))}
              </div>
              {isEditing && editable && (
                <div className="luckysheet-postil-dialog-resize">
                  {["lt", "mt", "lm", "rm", "rt", "lb", "mb", "rb"].map((v) => (
                    <div
                      key={v}
                      className={`luckysheet-postil-dialog-resize-item luckysheet-postil-dialog-resize-item-${v}`}
                      data-type={v}
                      onMouseDown={(e) => {
                        if (e.button !== 0) return;
                        const { nativeEvent } = e;
                        e.preventDefault();
                        onCommentBoxResizeStart(
                          context,
                          refs.globalCache,
                          nativeEvent,
                          { r, c, rc },
                          commentId,
                          v
                        );
                        e.stopPropagation();
                      }}
                    />
                  ))}
                </div>
              )}
              <div className="fortune-note-body">
                <ContentEditable
                  id={`comment-editor-${rc}`}
                  className="fortune-note-editor"
                  autoFocus={autoFocus}
                  allowEdit={editable}
                  spellCheck={false}
                  data-r={r}
                  data-c={c}
                  onKeyDown={(e) => {
                    e.stopPropagation();
                    if (e.key !== "Escape" || isComposingKey(e.nativeEvent)) {
                      return;
                    }
                    setContext((ctx) => {
                      removeEditingComment(ctx, refs.globalCache);
                    });
                    refs.cellInput.current?.focus({ preventScroll: true });
                  }}
                  onFocus={(e) => {
                    if (!editable) return;
                    refs.globalCache.editingCommentBoxEle =
                      e.target as HTMLDivElement;
                  }}
                  onMouseDown={(e) => {
                    if (picksReference(context)) e.preventDefault();
                    else editNote(r, c);
                    e.stopPropagation();
                  }}
                  onDoubleClick={(e) => {
                    e.stopPropagation();
                  }}
                  initialContent={notePlainText(value)}
                />
              </div>
            </div>
          </div>
        );
      })}
    </div>
  );
};

export default NotationBoxes;
