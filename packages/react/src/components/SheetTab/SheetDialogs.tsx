import {
  beginUndoGroup,
  duplicateSheet,
  locale,
  moveSheets,
  Sheet,
  unhideSheets,
} from "@lofcz/tinysheet-core";
import _ from "lodash";
import React, { useContext, useState } from "react";
import WorkbookContext from "../../context";
import { useDialog } from "../../hooks/useDialog";
import { activateSheetTab } from "./activate";
import { Button, DialogShell } from "../ui";

const END = "__end__";

const DialogButtons: React.FC<{
  onOk: () => void;
  onCancel: () => void;
}> = ({ onOk, onCancel }) => {
  const { context } = useContext(WorkbookContext);
  const { button } = locale(context);
  return (
    <>
      <Button variant="secondary" onClick={onCancel}>
        {button.cancel}
      </Button>
      <Button variant="primary" onClick={onOk}>
        {button.confirm}
      </Button>
    </>
  );
};

/** Up / Down in a list of options: the focus goes to the next one. */
function focusNextOption(e: React.KeyboardEvent<HTMLElement>) {
  const next = {
    ArrowDown: e.currentTarget.nextElementSibling,
    ArrowUp: e.currentTarget.previousElementSibling,
  }[e.key];
  if (next === undefined) return;
  e.preventDefault();
  (next as HTMLElement | null)?.focus();
}

/**
 * Excel's Move or Copy dialog: put the sheet (or the `group` it is selected
 * with) before another sheet or at the end, optionally as a copy
 * ("Name (2)", references to the original pointing at the copy). A copied
 * sheet becomes active.
 */
export const MoveOrCopyDialog: React.FC<{
  sheet: Sheet;
  group?: string[];
}> = ({ sheet, group }) => {
  const { context, setContext, refs } = useContext(WorkbookContext);
  const { hideDialog } = useDialog();
  const { sheetconfig } = locale(context);
  const sheets = _.sortBy(context.luckysheetfile, (s) => Number(s.order));
  const [before, setBefore] = useState<string>(() => {
    const i = sheets.findIndex((s) => s.id === sheet.id);
    return sheets[i + 1]?.id ?? END;
  });
  const [copy, setCopy] = useState(false);

  const onOk = () => {
    hideDialog();
    refs.cellInput.current?.focus({ preventScroll: true });
    const beforeId = before === END ? null : before;
    const ids = group?.includes(sheet.id!) ? group : [sheet.id!];
    if (!copy) {
      setContext((ctx) => {
        moveSheets(ctx, ids, beforeId);
      });
      return;
    }
    // every copy is an operation of its own, all of them one undo step
    const endGroup = beginUndoGroup(refs.globalCache);
    try {
      sheets
        .filter((s) => ids.includes(s.id!))
        .forEach((s, i) => {
          setContext(
            (ctx) => {
              const id = duplicateSheet(ctx, s.id!, {
                beforeSheetId: beforeId,
              });
              if (!id || i > 0) return;
              ctx.groupedSheetIds = undefined;
              activateSheetTab(ctx, id, refs.globalCache);
            },
            { addSheetOp: true }
          );
        });
    } finally {
      endGroup();
    }
  };

  return (
    <DialogShell
      title={sheetconfig.moveOrCopyTitle}
      className="fortune-sheet-dialog"
      onClose={hideDialog}
      id="fortune-move-copy-dialog"
      footer={<DialogButtons onOk={onOk} onCancel={hideDialog} />}
    >
      <div className="fortune-sheet-dialog-label">
        {sheetconfig.beforeSheet}
      </div>
      <div className="fortune-sheet-dialog-list" role="listbox">
        {[...sheets, null].map((s) => {
          const id = s?.id ?? END;
          return (
            <div
              key={id}
              role="option"
              aria-selected={before === id}
              className={before === id ? "on" : ""}
              onClick={() => setBefore(id)}
              onFocus={() => setBefore(id)}
              onKeyDown={focusNextOption}
              tabIndex={before === id ? 0 : -1}
            >
              {s ? s.name : sheetconfig.moveToEnd}
            </div>
          );
        })}
      </div>
      <label className="fortune-sheet-dialog-check" htmlFor="fortune-move-copy">
        <input
          id="fortune-move-copy"
          type="checkbox"
          checked={copy}
          onChange={(e) => setCopy(e.target.checked)}
        />
        {sheetconfig.createCopy}
      </label>
    </DialogShell>
  );
};

/** Excel's Unhide dialog, with several sheets selectable at once. */
export const UnhideDialog: React.FC = () => {
  const { context, setContext, refs } = useContext(WorkbookContext);
  const { hideDialog } = useDialog();
  const { sheetconfig } = locale(context);
  const hidden = _.sortBy(
    context.luckysheetfile.filter((s) => s.hide === 1),
    (s) => Number(s.order)
  );
  const [picked, setPicked] = useState<string[]>(
    hidden[0]?.id ? [hidden[0].id] : []
  );

  const toggle = (id: string, e: React.MouseEvent) => {
    if (e.ctrlKey || e.metaKey || e.shiftKey) {
      setPicked((p) =>
        p.includes(id) ? p.filter((x) => x !== id) : [...p, id]
      );
    } else {
      setPicked([id]);
    }
  };

  const onOk = () => {
    hideDialog();
    refs.cellInput.current?.focus({ preventScroll: true });
    if (picked.length === 0) return;
    setContext((ctx) => {
      unhideSheets(ctx, picked);
    });
  };

  return (
    <DialogShell
      title={sheetconfig.unhideTitle}
      className="fortune-sheet-dialog"
      onClose={hideDialog}
      id="fortune-unhide-dialog"
      footer={<DialogButtons onOk={onOk} onCancel={hideDialog} />}
    >
      <div className="fortune-sheet-dialog-label">
        {sheetconfig.unhideSheets}
      </div>
      <div
        className="fortune-sheet-dialog-list"
        role="listbox"
        aria-multiselectable="true"
      >
        {hidden.map((s) => (
          <div
            key={s.id}
            role="option"
            aria-selected={picked.includes(s.id!)}
            className={picked.includes(s.id!) ? "on" : ""}
            onClick={(e) => toggle(s.id!, e)}
            onDoubleClick={() => {
              hideDialog();
              setContext((ctx) => {
                unhideSheets(ctx, [s.id!]);
              });
            }}
            onKeyDown={(e) => {
              focusNextOption(e);
              if (e.key !== " ") return;
              e.preventDefault();
              setPicked((p) =>
                p.includes(s.id!) ? p.filter((x) => x !== s.id) : [...p, s.id!]
              );
            }}
            tabIndex={0}
          >
            <input
              type="checkbox"
              tabIndex={-1}
              readOnly
              checked={picked.includes(s.id!)}
              onClick={(e) => {
                e.stopPropagation();
                setPicked((p) =>
                  p.includes(s.id!)
                    ? p.filter((x) => x !== s.id)
                    : [...p, s.id!]
                );
              }}
            />
            {s.name}
          </div>
        ))}
      </div>
    </DialogShell>
  );
};
