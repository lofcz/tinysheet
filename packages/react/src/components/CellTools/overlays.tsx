import {
  applyDataTableUpdates,
  cellToolsLocale,
  dataTableUpdates,
  formatLocaleText,
  hasDataTables,
  isDataTableRecalcDeferred,
  produceContext,
} from "@lofcz/tinysheet-core";
import { original } from "immer";
import _ from "lodash";
import React, { useContext, useEffect, useRef, useState } from "react";
import { flushSync } from "react-dom";
import WorkbookContext from "../../context";
import { useRawContext } from "../PageLayout/shared";
import { activateOnKey } from "../Toolbar/Button";
import { frozenOffset } from "../SheetOverlay/frozenOffset";

/**
 * The result of Flash Fill / Advanced Filter next to the cells: how many
 * cells changed (with Undo) or records were found, or why nothing happened.
 */
export const CellToolsNotice: React.FC = () => {
  const { context, handleUndo, refs } = useContext(WorkbookContext);
  const notice = context.cellToolsNotice;
  const [shown, setShown] = useState<{ id: number; sheetId: string } | null>(
    null
  );
  /** The undo step of the command: the notice's Undo is for that one only. */
  const step = useRef<unknown>(undefined);
  const lastStep = () => _.last(refs.globalCache?.undoList);
  // (a later edit renders the notice again)
  const files = context.luckysheetfile;

  useEffect(() => {
    if (!notice) return undefined;
    step.current = lastStep();
    setShown({ id: notice.id, sheetId: context.currentSheetId });
    const timer = setTimeout(() => setShown(null), notice.error ? 6000 : 4000);
    return () => clearTimeout(timer);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [notice]);

  if (!notice || !files || shown?.id !== notice.id) return null;
  if (shown.sheetId !== context.currentSheetId) return null;
  const t = cellToolsLocale(context);
  const sel = context.luckysheet_select_save?.[0];
  const range = notice.range ?? (sel && { row: sel.row, column: sel.column });
  if (!range) return null;
  const offset = frozenOffset(
    context,
    refs.globalCache?.freezen?.[context.currentSheetId],
    range.row[0],
    range.column[1]
  );
  const top =
    offset.top +
    (range.row[0] === 0 ? 0 : (context.visibledatarow[range.row[0] - 1] ?? 0));
  const left = offset.left + (context.visibledatacolumn[range.column[1]] ?? 0);

  let text: string;
  let undo = false;
  if (notice.kind === "flashFill") {
    if (notice.error === "noPattern") text = t.flashFill.noPattern;
    else if (notice.error) text = t.flashFill.noData;
    else {
      text =
        notice.count === 1
          ? t.flashFill.filledOne
          : formatLocaleText(t.flashFill.filled, { count: notice.count });
      undo = lastStep() === step.current;
    }
  } else if (notice.error) {
    text =
      {
        invalidList: t.advancedFilter.errList,
        invalidCriteria: t.advancedFilter.errCriteria,
        copyOverlapsList: t.advancedFilter.errOverlap,
      }[notice.error] ?? t.advancedFilter.errCopyTo;
  } else {
    text = formatLocaleText(t.advancedFilter.result, {
      matched: notice.count,
      total: notice.total ?? notice.count,
    });
  }

  return (
    // eslint-disable-next-line jsx-a11y/no-noninteractive-element-interactions
    <div
      className={`fortune-cell-tools-notice${notice.error ? " error" : ""}`}
      role="status"
      style={{ top, left: left + 6 }}
      onMouseDown={(e) => e.stopPropagation()}
    >
      <span>{text}</span>
      {undo && (
        <span
          className="fortune-cell-tools-notice-action"
          role="button"
          tabIndex={0}
          onKeyDown={activateOnKey}
          onClick={() => {
            setShown(null);
            handleUndo();
          }}
        >
          {t.flashFill.undo}
        </span>
      )}
    </div>
  );
};

/**
 * Keeps data table bodies up to date: after a workbook change, recompute
 * the tables on a throw-away draft and write the values that differ (no
 * undo step: the bodies follow the model, also after undo / redo). Writing
 * them is no such change: with RAND in the model they would never settle.
 */
export const DataTableAutoRecalc: React.FC = () => {
  const { context, setContext } = useContext(WorkbookContext);
  const files = context.luckysheetfile;
  const raw = useRawContext();
  const active =
    context.allowEdit !== false &&
    hasDataTables(context) &&
    // "Automatic except for data tables" and "Manual": F9 recalculates them
    !isDataTableRecalcDeferred(context);
  const latestFiles = useRef(files);
  latestFiles.current = files;
  const settled = useRef<unknown>(undefined);

  useEffect(() => {
    if (!active) return undefined;
    const timer = setTimeout(() => {
      const from = raw().luckysheetfile;
      if (from === settled.current) return;
      let updates: ReturnType<typeof dataTableUpdates> = [];
      produceContext(raw(), (draft) => {
        updates = dataTableUpdates(draft);
      });
      if (updates.length === 0) return;
      let current = false;
      flushSync(() =>
        setContext(
          (ctx) => {
            // changed since: the bodies are computed again
            current = original(ctx)?.luckysheetfile === from;
            applyDataTableUpdates(ctx, updates);
          },
          { noHistory: true }
        )
      );
      if (current) settled.current = latestFiles.current;
    }, 50);
    return () => clearTimeout(timer);
    // (`raw` changes with the context outside a Workbook)
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [files, active, setContext]);

  return null;
};
