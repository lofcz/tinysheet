import {
  absoluteRangeText,
  cellToolsLocale,
  Context,
  getSheetIndex,
  locale,
  sheetNameById,
  sparklineRangeText,
} from "@lofcz/tinysheet-core";
import React, {
  useContext,
  useEffect,
  useRef,
  useSyncExternalStore,
} from "react";
import { createPortal } from "react-dom";
import WorkbookContext from "../../context";
import { useDialog } from "../../hooks/useDialog";
import { SquareDashedMousePointer, X } from "lucide-react";
import { Button, IconButton, ICON_STROKE } from "../ui";
import { activateSheetTab } from "../SheetTab/activate";
import { activateOnKey } from "../Toolbar/Button";

/*
 * Excel's collapsible reference fields: the dialog steps aside while the
 * user selects a range on the sheet, a small bar shows the reference, and
 * the dialog comes back with the field filled, on the sheet and with the
 * selection it was opened with.
 */

type PickOptions = {
  label: string;
  /** "A1:C9" instead of "$A$1:$C$9". */
  relative?: boolean;
  /** Called with the picked reference, or null when cancelled. */
  onDone: (ref: string | null) => void;
};

type Pick = PickOptions & {
  /** The workbook whose dialog asks. */
  owner: object;
  sheetId: string;
  selection: Context["luckysheet_select_save"];
};

let current: Pick | null = null;
const listeners = new Set<() => void>();

function setCurrent(pick: Pick | null) {
  current = pick;
  listeners.forEach((l) => l());
}

function subscribe(listener: () => void) {
  listeners.add(listener);
  return () => {
    listeners.delete(listener);
  };
}

const getSnapshot = () => current;

/** Closes the dialog of the caller and lets the user pick a reference. */
export function useRefPick() {
  const { context, refs } = useContext(WorkbookContext);
  const { hideDialog } = useDialog();
  return (options: PickOptions) => {
    hideDialog();
    setCurrent({
      ...options,
      owner: refs.workbookContainer,
      sheetId: context.currentSheetId,
      selection: context.luckysheet_select_save,
    });
  };
}

/** The last selected range, with its sheet's name when that is not `sheetId`. */
export function selectionRefText(
  context: Context,
  sheetId: string,
  relative = false
) {
  const sel = context.luckysheet_select_save;
  const last = sel?.[sel.length - 1];
  if (!last) return "";
  const { row, column } = last;
  return (relative ? sparklineRangeText : absoluteRangeText)(
    context.currentSheetId === sheetId
      ? null
      : sheetNameById(context, context.currentSheetId),
    row[0],
    column[0],
    row[1],
    column[1]
  );
}

const NAVIGATION_KEYS = new Set([
  "ArrowUp",
  "ArrowDown",
  "ArrowLeft",
  "ArrowRight",
  "Home",
  "End",
  "PageUp",
  "PageDown",
  "Tab",
  "F8",
  "Shift",
  "Control",
  "Alt",
  "Meta",
]);

/** Keys that select cells; the others would edit the sheet meanwhile. */
function selectsCells(e: KeyboardEvent) {
  if (e.altKey && e.key.startsWith("Arrow")) return false;
  if (e.key === " ") return e.ctrlKey || e.shiftKey;
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "a") return true;
  return NAVIGATION_KEYS.has(e.key);
}

/** The bar shown while picking (a sheet overlay). */
export const RefPickBar: React.FC = () => {
  const { context, setContext, refs } = useContext(WorkbookContext);
  const owner = refs.workbookContainer;
  const any = useSyncExternalStore(subscribe, getSnapshot, getSnapshot);
  const pick = any?.owner === owner ? any : null;
  const { button } = locale(context);
  const barRef = useRef<HTMLDivElement>(null);
  const container = owner?.current;
  const ref = pick
    ? selectionRefText(context, pick.sheetId, pick.relative)
    : "";

  const finish = (picked: string | null) => {
    if (!pick) return;
    setCurrent(null);
    setContext(
      (ctx) => {
        if (ctx.currentSheetId === pick.sheetId) {
          ctx.luckysheet_select_save = pick.selection;
          return;
        }
        // (deleted meanwhile: the dialog opens on the sheet shown)
        if (getSheetIndex(ctx, pick.sheetId) == null) return;
        activateSheetTab(ctx, pick.sheetId, refs.globalCache);
        const view = ctx.sheetScrollRecord[pick.sheetId];
        if (view) view.luckysheet_select_save = pick.selection;
      },
      { noHistory: true }
    );
    pick.onDone(picked);
  };
  const latest = useRef({ ref, finish });
  latest.current = { ref, finish };

  const picking = !!pick;
  useEffect(() => {
    if (!picking || !container) return undefined;
    const stop = (e: Event) => {
      e.preventDefault();
      e.stopPropagation();
    };
    const onKeyDown = (e: KeyboardEvent) => {
      const target = e.target as Node;
      if (target !== document.body && !container.contains(target)) return;
      if (e.key === "Escape") {
        stop(e);
        latest.current.finish(null);
        return;
      }
      if (barRef.current?.contains(target)) return;
      if (e.key === "Enter") {
        stop(e);
        latest.current.finish(latest.current.ref || null);
      } else if (!selectsCells(e)) stop(e);
    };
    // the selection's border and corner would move or fill its cells
    const onMouseDown = (e: MouseEvent) => {
      const handle = (e.target as HTMLElement).closest(
        ".luckysheet-cs-draghandle, .luckysheet-cs-fillhandle"
      );
      if (handle) stop(e);
    };
    const cells = refs.cellArea.current;
    window.addEventListener("keydown", onKeyDown, true);
    cells?.addEventListener("mousedown", onMouseDown, true);
    cells?.addEventListener("dblclick", stop, true);
    cells?.addEventListener("contextmenu", stop, true);
    return () => {
      window.removeEventListener("keydown", onKeyDown, true);
      cells?.removeEventListener("mousedown", onMouseDown, true);
      cells?.removeEventListener("dblclick", stop, true);
      cells?.removeEventListener("contextmenu", stop, true);
    };
  }, [picking, container, refs.cellArea]);

  // a workbook that goes away takes its dialog along
  useEffect(
    () => () => {
      if (current?.owner === owner) setCurrent(null);
    },
    [owner]
  );

  if (!pick || !container) return null;
  const t = cellToolsLocale(context);
  return createPortal(
    // eslint-disable-next-line jsx-a11y/no-noninteractive-element-interactions
    <div
      ref={barRef}
      className="fortune-cell-tools-pick"
      role="dialog"
      aria-label={pick.label}
      onMouseDown={(e) => e.stopPropagation()}
    >
      <span className="fortune-cell-tools-pick-label">{pick.label}</span>
      <span className="fortune-cell-tools-pick-ref" aria-live="polite">
        {ref}
      </span>
      <Button size="sm" variant="primary" onClick={() => finish(ref || null)}>
        {t.goalSeek.ok}
      </Button>
      <IconButton
        size="sm"
        icon={X}
        label={button.cancel}
        className="fortune-cell-tools-pick-close"
        onClick={() => finish(null)}
      />
    </div>,
    container
  );
};

/** A labelled reference input with a "select on the sheet" button. */
export const RefField: React.FC<{
  label: string;
  value: string;
  onChange: (v: string) => void;
  /** Collapse the dialog and pick on the sheet. */
  onPick?: () => void;
  disabled?: boolean;
  id: string;
}> = ({ label, value, onChange, onPick, disabled, id }) => (
  <div className="fortune-dt-field">
    <label className="fortune-dt-label" htmlFor={id}>
      {label}
    </label>
    <div className="fortune-dt-input-group">
      <input
        id={id}
        className="fortune-dt-input"
        value={value}
        disabled={disabled}
        spellCheck={false}
        autoComplete="off"
        onChange={(e) => onChange(e.target.value)}
      />
      {onPick && !disabled && (
        <div
          className="fortune-dt-picker"
          role="button"
          tabIndex={0}
          aria-label={label}
          title={label}
          onKeyDown={activateOnKey}
          onClick={onPick}
        >
          <SquareDashedMousePointer size={16} strokeWidth={ICON_STROKE} />
        </div>
      )}
    </div>
  </div>
);
