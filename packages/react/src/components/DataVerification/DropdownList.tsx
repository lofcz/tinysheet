import {
  activeCellRange,
  clearEditMode,
  delFunctionGroup,
  getCellValue,
  getDropdownList,
  getFlowdata,
  getSheetIndex,
  isAllowEdit,
  isComposingKey,
  isKeyFromForeignControl,
  mergeBorder,
  setDropcownValue,
} from "@lofcz/tinysheet-core";
import type { Context } from "@lofcz/tinysheet-core";
import React, {
  useCallback,
  useContext,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
} from "react";
import WorkbookContext from "../../context";
import SVGIcon from "../SVGIcon";
import { frozenOffset } from "../SheetOverlay/frozenOffset";

import "./index.css";

/** Height of an entry (index.css). */
const ROW_HEIGHT = 24;
/** Entries in the DOM at once: a list may come from a whole column. */
const WINDOW_ROWS = 60;

/** The list rule of the active cell (other rules have no list). */
function activeListRule(ctx: Context) {
  const [cell] = activeCellRange(ctx);
  const index = getSheetIndex(ctx, ctx.currentSheetId);
  if (!cell || index == null) return null;
  const [r] = cell.row;
  const [c] = cell.column;
  const rule = ctx.luckysheetfile[index].dataVerification?.[`${r}_${c}`];
  return rule?.type === "dropdown" ? { r, c, rule } : null;
}

/** The entries ticked in a cell that takes several. */
function tickedEntries(ctx: Context, r: number, c: number): string[] {
  const value = getCellValue(r, c, getFlowdata(ctx)!);
  return value == null || value === "" ? [] : `${value}`.split(",");
}

const DropDownList: React.FC = () => {
  const { context, setContext, refs } = useContext(WorkbookContext);
  const containerRef = useRef<HTMLDivElement>(null);
  /** What was typed into the cell since the list opened. */
  const [filterText, setFilterText] = useState("");
  /** The entry reached with the arrows or the pointer, null before that. */
  const [reached, setReached] = useState<number | null>(null);
  const [scrollTop, setScrollTop] = useState(0);

  const { currentSheetId, luckysheet_select_save, luckysheetfile } = context;
  const cell = useMemo(
    () => activeListRule(context),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [currentSheetId, luckysheet_select_save, luckysheetfile]
  );
  const entries = useMemo(
    () =>
      cell
        ? getDropdownList(
            context,
            cell.rule.value1,
            cell.r,
            cell.c,
            cell.rule.anchor
          ).map(String)
        : [],
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [cell]
  );
  const list = useMemo(() => {
    const text = filterText.toLowerCase();
    return text
      ? entries.filter((entry) => entry.toLowerCase().includes(text))
      : entries;
  }, [entries, filterText]);
  const isMul = cell?.rule.type2 === "true";
  const ticked = cell && isMul ? tickedEntries(context, cell.r, cell.c) : [];

  // Typed text is what Enter enters, so an entry is marked for it only when
  // it is that entry, or when the rule accepts nothing but the entries.
  const marked = useMemo(() => {
    if (!cell) return -1;
    if (!filterText) {
      const data = getFlowdata(context);
      const shown = getCellValue(cell.r, cell.c, data!, "m");
      return Math.max(0, list.indexOf(`${shown ?? ""}`));
    }
    const exact = list.indexOf(filterText);
    if (exact >= 0) return exact;
    const text = filterText.toLowerCase();
    const same = list.findIndex((entry) => entry.toLowerCase() === text);
    if (same >= 0) return same;
    const { prohibitInput, errorStyle } = cell.rule;
    return prohibitInput && (errorStyle ?? "stop") === "stop" ? 0 : -1;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [cell, list, filterText]);
  const active = Math.min(reached ?? marked, list.length - 1);

  useEffect(() => setReached(null), [list]);

  const close = useCallback(() => {
    setContext((ctx) => {
      ctx.dataVerificationDropDownList = false;
    });
  }, [setContext]);

  /** Enters `entry`, or ticks it when the cell takes several. */
  const pick = useCallback(
    (entry: string) => {
      setContext((ctx) => {
        const target = activeListRule(ctx);
        if (!target || !isAllowEdit(ctx, activeCellRange(ctx))) {
          ctx.dataVerificationDropDownList = false;
          return;
        }
        const { r, c, rule } = target;
        const several = rule.type2 === "true";
        const now = several ? tickedEntries(ctx, r, c) : [];
        // the entry replaces the cell's formula, as a typed value does
        const old = getFlowdata(ctx)?.[r]?.[c];
        if (old?.f != null) {
          delFunctionGroup(ctx, r, c);
          delete old.f;
        }
        setDropcownValue(
          ctx,
          entry,
          now.includes(entry)
            ? now.filter((other) => other !== entry)
            : [...now, entry]
        );
        ctx.luckysheetCellUpdate = [];
        clearEditMode(ctx);
        ctx.dataVerificationDropDownList = several;
      });
      refs.cellInput.current?.focus({ preventScroll: true });
    },
    [refs.cellInput, setContext]
  );

  // The grid keeps the focus: its keys go to the open list first.
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (list.length === 0) return;
      const target = e.target as Node;
      if (
        !containerRef.current?.contains(target) &&
        (!refs.workbookContainer.current?.contains(target) ||
          isKeyFromForeignControl(
            e,
            refs.cellInput.current,
            refs.fxInput.current
          ))
      ) {
        return;
      }
      if (isComposingKey(e) || e.ctrlKey || e.metaKey || e.altKey) return;
      if (e.key === "ArrowDown") {
        setReached(active < list.length - 1 ? active + 1 : 0);
      } else if (e.key === "ArrowUp") {
        setReached(active > 0 ? active - 1 : list.length - 1);
      } else if ((e.key === "Enter" || e.key === "Tab") && active >= 0) {
        pick(list[active]);
        // the edit is over: the grid moves on with the key
        if (!isMul) return;
      } else if (
        e.key === "Escape" &&
        context.luckysheetCellUpdate.length === 0
      ) {
        close();
      } else {
        return;
      }
      e.preventDefault();
      e.stopPropagation();
    };
    document.addEventListener("keydown", onKeyDown, true);
    return () => document.removeEventListener("keydown", onKeyDown, true);
  }, [
    active,
    close,
    context.luckysheetCellUpdate.length,
    isMul,
    list,
    pick,
    refs.cellInput,
    refs.fxInput,
    refs.workbookContainer,
  ]);

  // Listening from the next tick: the press that opened the list (the cell's chevron on mouse
  // down) is still bubbling to the document when the list mounts and must not close it.
  useEffect(() => {
    const onMouseDown = (e: MouseEvent) => {
      if (
        containerRef.current &&
        !containerRef.current.contains(e.target as HTMLElement)
      ) {
        close();
      }
    };
    const timer = window.setTimeout(
      () => document.addEventListener("mousedown", onMouseDown),
      0
    );
    return () => {
      window.clearTimeout(timer);
      document.removeEventListener("mousedown", onMouseDown);
    };
  }, [close]);

  // the text of the cell editor filters the list as it changes
  useEffect(() => {
    const input = refs.cellInput.current;
    if (!input) return undefined;
    const read = () => setFilterText(input.textContent || "");
    const observer = new MutationObserver(read);
    observer.observe(input, {
      childList: true,
      subtree: true,
      characterData: true,
    });
    read();
    return () => observer.disconnect();
  }, [refs.cellInput]);

  // the list scrolls to the entry the arrows reach
  useLayoutEffect(() => {
    const el = containerRef.current;
    if (!el || active < 0) return;
    const top = active * ROW_HEIGHT;
    if (top < el.scrollTop) el.scrollTop = top;
    else if (top + ROW_HEIGHT > el.scrollTop + el.clientHeight)
      el.scrollTop = top + ROW_HEIGHT - el.clientHeight;
    setScrollTop(el.scrollTop);
  }, [active, list]);

  if (!cell || list.length === 0) return null;

  const data = getFlowdata(context);
  const merged = data && mergeBorder(context, data, cell.r, cell.c);
  const top = merged ? merged.row[1] : context.visibledatarow[cell.r];
  let left = cell.c === 0 ? 0 : context.visibledatacolumn[cell.c - 1];
  if (merged) [left] = merged.column;
  const offset = frozenOffset(
    context,
    refs.globalCache.freezen?.[context.currentSheetId],
    cell.r,
    cell.c
  );
  const first = Math.max(
    0,
    Math.min(list.length - WINDOW_ROWS, Math.floor(scrollTop / ROW_HEIGHT) - 20)
  );
  const visible = list.slice(first, first + WINDOW_ROWS);
  return (
    <div
      id="luckysheet-dataVerification-dropdown-List"
      style={{ left: left + offset.left, top: top + offset.top }}
      ref={containerRef}
      onClick={(e) => e.stopPropagation()}
      onScroll={(e) => setScrollTop(e.currentTarget.scrollTop)}
      tabIndex={-1}
      onMouseDown={(e) => e.stopPropagation()}
      onMouseUp={(e) => e.stopPropagation()}
    >
      <div
        role="presentation"
        style={{
          paddingTop: first * ROW_HEIGHT,
          paddingBottom: (list.length - first - visible.length) * ROW_HEIGHT,
        }}
      >
        {visible.map((entry, offsetInWindow) => {
          const i = first + offsetInWindow;
          return (
            <div
              className={`dropdown-List-item${i === active ? " active" : ""}`}
              key={entry}
              onClick={() => pick(entry)}
              tabIndex={0}
              style={
                i === active ? { background: "var(--fortune-accent-soft)" } : {}
              }
              onMouseMove={() => setReached(i)}
            >
              <SVGIcon
                name="check"
                width={12}
                style={{
                  verticalAlign: "middle",
                  display: ticked.includes(entry) ? "inline" : "none",
                }}
              />
              {entry}
            </div>
          );
        })}
      </div>
    </div>
  );
};
export default DropDownList;
