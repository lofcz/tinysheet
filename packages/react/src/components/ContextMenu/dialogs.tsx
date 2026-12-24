import {
  api,
  canDeleteSpans,
  canInsertSpans,
  deleteCells,
  deleteRowCol,
  editGroupedSheets,
  filterOwnedRows,
  getSheetIndex,
  insertCells,
  insertRowCol,
  locale,
  spansToDelete,
  withUndoGroup,
  Context,
} from "@lofcz/tinysheet-core";
import React, { useContext, useEffect, useRef, useState } from "react";
import WorkbookContext, { SetContextOptions } from "../../context";
import { ModalContext } from "../../context/modal";
import { useAlert } from "../../hooks/useAlert";
import Dialog from "../Dialog";

export type InsertDeleteChoice =
  | "shiftRight"
  | "shiftDown"
  | "shiftLeft"
  | "shiftUp"
  | "entireRow"
  | "entireColumn";

type Range = { row: number[]; column: number[] };

/** Some selections carry a single index; make them [start, end]. */
export function normalizeRange(range: Range): Range {
  const pair = (a: number[]) => {
    const start = a[0];
    const end = a[1] ?? start;
    return [Math.min(start, end), Math.max(start, end)];
  };
  return { row: pair(range.row), column: pair(range.column) };
}

/**
 * Runs Insert / Delete for `range`. Entire rows / columns go through the
 * row-column ops so undo and collaboration see a structural change.
 * Returns an error key when the operation was refused.
 */
export function runInsertDelete(
  draftCtx: Context,
  mode: "insert" | "delete",
  choice: InsertDeleteChoice,
  selection: Range
): string | null {
  const range = normalizeRange(selection);
  const [r1, r2] = range.row;
  const [c1, c2] = range.column;
  const id = draftCtx.currentSheetId;
  try {
    if (choice === "entireRow" || choice === "entireColumn") {
      const type = choice === "entireRow" ? "row" : "column";
      const [start, end] = type === "row" ? [r1, r2] : [c1, c2];
      if (mode === "insert") {
        insertRowCol(draftCtx, {
          type,
          index: start,
          count: end - start + 1,
          direction: "lefttop",
          id,
        });
      } else {
        deleteRowCol(draftCtx, { type, start, end, id });
      }
    } else if (mode === "insert") {
      const shift = choice === "shiftRight" ? "right" : "down";
      if (insertCells(draftCtx, range, shift)) {
        // each grouped sheet shifts its own cells (Excel)
        editGroupedSheets(draftCtx, (sheetId) =>
          insertCells(draftCtx, range, shift, sheetId)
        );
      }
    } else {
      const shift = choice === "shiftLeft" ? "left" : "up";
      if (deleteCells(draftCtx, range, shift)) {
        editGroupedSheets(draftCtx, (sheetId) =>
          deleteCells(draftCtx, range, shift, sheetId)
        );
      }
    }
  } catch (e: any) {
    return e?.message || "error";
  }
  return null;
}

/** The SetContext options that make a row/column change undoable. */
export function insertDeleteOptions(
  ctx: Context,
  mode: "insert" | "delete",
  choice: InsertDeleteChoice,
  selection: Range
): SetContextOptions {
  if (choice !== "entireRow" && choice !== "entireColumn") return {};
  const range = normalizeRange(selection);
  const type = choice === "entireRow" ? "row" : "column";
  const [start, end] = type === "row" ? range.row : range.column;
  const id = ctx.currentSheetId;
  if (mode === "insert") {
    return {
      insertRowColOp: {
        type,
        index: start,
        count: end - start + 1,
        direction: "lefttop",
        id,
      },
    };
  }
  return { deleteRowColOp: { type, start, end, id } };
}

/**
 * Inserts or deletes; entire rows or columns of several ranges are one undo
 * step, all or none. Rows a filter hides are not deleted.
 */
export function useInsertDeleteRunner() {
  const { setContext, context, refs } = useContext(WorkbookContext);
  const { showAlert } = useAlert();
  const { cellMenu, rightclick } = locale(context);
  return (
    mode: "insert" | "delete",
    choice: InsertDeleteChoice,
    selection: Range | Range[]
  ) => {
    let error: string | null = null;
    const ranges = [selection].flat().map(normalizeRange);
    const change = (
      range: Range,
      allowed: (draftCtx: Context) => boolean = () => true
    ) =>
      setContext(
        (draftCtx) => {
          if (allowed(draftCtx)) {
            error = runInsertDelete(draftCtx, mode, choice, range) ?? error;
          }
          draftCtx.contextMenu = {};
        },
        insertDeleteOptions(context, mode, choice, range)
      );
    if (!choice.startsWith("entire")) {
      ranges.forEach((range) => change(range));
    } else {
      const type = choice === "entireRow" ? "row" : "column";
      const selected = ranges.map((range) => range[type]);
      const spans =
        mode === "delete"
          ? spansToDelete(context, type, selected)
          : selected
              .map(([start, end]): [number, number] => [start, end])
              .sort((a, b) => b[0] - a[0]);
      const can = mode === "delete" ? canDeleteSpans : canInsertSpans;
      let allowed = false;
      withUndoGroup(refs.globalCache, () =>
        spans.forEach((span, i) =>
          change({ ...ranges[0], [type]: span }, (draftCtx) => {
            if (i > 0) return allowed;
            try {
              allowed = can(draftCtx, type, spans);
            } catch (e: any) {
              allowed = false;
              error = e?.message || "error";
            }
            return allowed;
          })
        )
      );
      if (spans.length === 0) {
        setContext((draftCtx) => {
          draftCtx.contextMenu = {};
        });
      }
    }
    // setContext runs the recipe synchronously in event handlers; report
    // refusals once it has
    window.setTimeout(() => {
      if (!error) return;
      const messages: Record<string, string> = {
        partMC: cellMenu.partMC,
        tableShift: cellMenu.tableShift,
        maxExceeded: cellMenu.overLimit,
        readOnly:
          choice === "entireColumn"
            ? rightclick.cannotInsertOnColumnReadOnly
            : rightclick.cannotInsertOnRowReadOnly,
      };
      if (messages[error]) showAlert(messages[error], "ok");
    });
  };
}

/** Excel's Insert… / Delete… dialog. */
export const InsertDeleteDialog: React.FC<{
  mode: "insert" | "delete";
  range: Range;
}> = ({ mode, range }) => {
  const { context, refs } = useContext(WorkbookContext);
  const { hideModal: hide } = useContext(ModalContext);
  // give the keyboard back to the sheet when the dialog closes
  const hideModal = () => {
    hide();
    refs.cellInput.current?.focus({ preventScroll: true });
  };
  const { cellMenu } = locale(context);
  const run = useInsertDeleteRunner();
  const { row, column } = normalizeRange(range);
  const rows = row[1] - row[0] + 1;
  const cols = column[1] - column[0] + 1;
  const choices: InsertDeleteChoice[] =
    mode === "insert"
      ? ["shiftRight", "shiftDown", "entireRow", "entireColumn"]
      : ["shiftLeft", "shiftUp", "entireRow", "entireColumn"];
  // Excel shifts along the selection's short side by default
  const [choice, setChoice] = useState<InsertDeleteChoice>(
    rows > cols ? choices[0] : choices[1]
  );
  const firstRef = useRef<HTMLInputElement>(null);
  const hideRef = useRef(hideModal);
  hideRef.current = hideModal;
  useEffect(() => {
    firstRef.current?.focus();
    // Esc closes the dialog even when the focus has gone back to the sheet
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key !== "Escape") return;
      e.preventDefault();
      e.stopPropagation();
      hideRef.current();
    };
    document.addEventListener("keydown", onKeyDown, true);
    return () => document.removeEventListener("keydown", onKeyDown, true);
  }, []);

  const submit = () => {
    hideModal();
    run(mode, choice, range);
  };

  return (
    <Dialog
      type="yesno"
      title={mode === "insert" ? cellMenu.insertTitle : cellMenu.deleteTitle}
      onOk={submit}
      onCancel={hideModal}
    >
      <div
        className="fortune-cellmenu-dialog"
        onKeyDown={(e) => {
          if (e.key === "Enter") {
            e.preventDefault();
            submit();
          }
        }}
      >
        <div
          className="fortune-cellmenu-dialog-options"
          role="radiogroup"
          aria-label={
            mode === "insert" ? cellMenu.insertTitle : cellMenu.deleteTitle
          }
        >
          {choices.map((c) => (
            <label
              key={c}
              className="fortune-cellmenu-dialog-option"
              htmlFor={`fortune-${mode}-cells-${c}`}
            >
              <input
                id={`fortune-${mode}-cells-${c}`}
                ref={c === choice ? firstRef : undefined}
                type="radio"
                name={`fortune-${mode}-cells`}
                value={c}
                checked={choice === c}
                onChange={() => setChoice(c)}
              />
              <span>{cellMenu[c]}</span>
            </label>
          ))}
        </div>
      </div>
    </Dialog>
  );
};

/** Row Height… / Column Width… dialog. */
export const SizeDialog: React.FC<{
  type: "row" | "column";
  initial: number | "";
  targets: number[];
}> = ({ type, initial, targets }) => {
  const { context, setContext, refs } = useContext(WorkbookContext);
  const { hideModal: hide } = useContext(ModalContext);
  const hideModal = () => {
    hide();
    refs.cellInput.current?.focus({ preventScroll: true });
  };
  const { cellMenu, info } = locale(context);
  const [value, setValue] = useState(initial === "" ? "" : String(initial));
  const [error, setError] = useState("");
  const inputRef = useRef<HTMLInputElement>(null);
  const max = type === "row" ? 545 : 2038;
  useEffect(() => {
    inputRef.current?.focus();
    inputRef.current?.select();
  }, []);

  const submit = () => {
    const size = Math.round(Number(value));
    if (value.trim() === "" || !(size >= 0 && size <= max)) {
      setError(
        type === "row" ? info.tipRowHeightLimit : info.tipColumnWidthLimit
      );
      inputRef.current?.select();
      return;
    }
    hideModal();
    const lines = targets.map(String);
    const list: Record<string, number> = {};
    targets.forEach((i) => {
      list[i] = size;
    });
    setContext((draftCtx) => {
      draftCtx.contextMenu = {};
      // Excel: 0 hides, any other size shows what was hidden by hand
      if (size === 0) {
        api.hideRowOrColumn(draftCtx, lines, type);
        return;
      }
      if (type === "row") {
        const index = getSheetIndex(draftCtx, draftCtx.currentSheetId)!;
        const filtered = filterOwnedRows(draftCtx.luckysheetfile[index]);
        api.showRowOrColumn(
          draftCtx,
          lines.filter((r) => !(r in filtered)),
          type
        );
        api.setRowHeight(draftCtx, list, {}, true);
      } else {
        api.showRowOrColumn(draftCtx, lines, type);
        api.setColumnWidth(draftCtx, list, {}, true);
      }
    });
  };

  const label =
    type === "row" ? cellMenu.rowHeightLabel : cellMenu.columnWidthLabel;
  return (
    <Dialog
      type="yesno"
      title={
        type === "row" ? cellMenu.rowHeightTitle : cellMenu.columnWidthTitle
      }
      onOk={submit}
      onCancel={hideModal}
    >
      <div className="fortune-cellmenu-dialog">
        <label
          className="fortune-cellmenu-dialog-field"
          htmlFor={`fortune-${type}-size-input`}
        >
          <span>{label}</span>
          <input
            id={`fortune-${type}-size-input`}
            ref={inputRef}
            type="number"
            min={0}
            aria-invalid={!!error}
            max={max}
            className="fortune-cellmenu-dialog-input"
            value={value}
            onChange={(e) => {
              setValue(e.target.value);
              setError("");
            }}
            onKeyDown={(e) => {
              e.stopPropagation();
              if (e.key === "Enter") {
                e.preventDefault();
                submit();
              } else if (e.key === "Escape") {
                hideModal();
              }
            }}
          />
        </label>
        {error && (
          <div className="fortune-cellmenu-dialog-error" role="alert">
            {error}
          </div>
        )}
      </div>
    </Dialog>
  );
};
