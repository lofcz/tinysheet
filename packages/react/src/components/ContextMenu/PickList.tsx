import {
  Context,
  getFlowdata,
  resolveTypedInput,
  updateCell,
} from "@lofcz/tinysheet-core";
import React, {
  useContext,
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
} from "react";
import WorkbookContext from "../../context";
import { useOutsideClick } from "../../hooks/useOutsideClick";

export type PickListState = {
  r: number;
  c: number;
  left: number;
  /** the bottom edge of the cell; the list opens under it */
  top: number;
  /** the top edge of the cell; the list ends there when it opens above */
  cellTop: number;
  minWidth: number;
  values: string[];
};

/** Height of an entry (cellMenu.css). */
const ROW_HEIGHT = 24;
/** Entries in the DOM at once: a column may hold any number of texts. */
const WINDOW_ROWS = 60;

/** What to type into the cell to get the picked text, not a number or formula. */
function textEntry(ctx: Context, r: number, c: number, text: string) {
  const format = getFlowdata(ctx)?.[r]?.[c]?.ct?.fa;
  const typed =
    /^[='+@-]/.test(text) || resolveTypedInput(text, format).v !== text;
  return typed && format !== "@" ? `'${text}` : text;
}

/** "Pick From Drop-down List…": a listbox under the active cell. */
const PickList: React.FC<{ state: PickListState; onClose: () => void }> = ({
  state,
  onClose,
}) => {
  const { context, setContext, refs } = useContext(WorkbookContext);
  const [active, setActive] = useState(0);
  const listRef = useRef<HTMLDivElement>(null);
  const [scrollTop, setScrollTop] = useState(0);
  const count = state.values.length;
  const first = Math.max(
    0,
    Math.min(count - WINDOW_ROWS, Math.floor(scrollTop / ROW_HEIGHT) - 20)
  );
  const visible = state.values.slice(first, first + WINDOW_ROWS);
  useLayoutEffect(() => {
    const el = listRef.current;
    const parent = el?.offsetParent?.getBoundingClientRect();
    if (!el || !parent) return;
    const { width, height } = el.getBoundingClientRect();
    const bottom = Math.min(
      parent.bottom,
      document.documentElement.clientHeight || window.innerHeight
    );
    const above = state.cellTop - height;
    if (parent.top + state.top + height > bottom && above >= 0)
      el.style.top = `${above}px`;
    el.style.left = `${Math.max(0, Math.min(state.left, parent.width - width))}px`;
  }, [state]);
  useOutsideClick(listRef, onClose, [onClose]);
  useEffect(() => {
    listRef.current?.focus();
  }, []);
  // another editor's rows and columns move the cell from under the list, or
  // delete it
  const data = getFlowdata(context);
  const place = [
    context.currentSheetId,
    data?.length,
    data?.[0]?.length,
  ].join();
  const openedAt = useRef(place);
  useEffect(() => {
    if (place === openedAt.current) return;
    onClose();
    refs.cellInput.current?.focus();
  }, [place, onClose, refs]);
  useEffect(() => {
    // the cell scrolls away from under the list
    const onWheel = (e: WheelEvent) => {
      if (!listRef.current?.contains(e.target as Node)) onClose();
    };
    document.addEventListener("wheel", onWheel, true);
    window.addEventListener("resize", onClose);
    return () => {
      document.removeEventListener("wheel", onWheel, true);
      window.removeEventListener("resize", onClose);
    };
  }, [onClose]);
  useEffect(() => {
    const el = listRef.current;
    if (!el) return;
    const list = el.firstElementChild as HTMLElement;
    const top = list.offsetTop + active * ROW_HEIGHT;
    if (top < el.scrollTop) el.scrollTop = top;
    else if (top + ROW_HEIGHT > el.scrollTop + el.clientHeight)
      el.scrollTop = top + ROW_HEIGHT - el.clientHeight;
    setScrollTop(el.scrollTop);
  }, [active]);

  const choose = (value: string) => {
    onClose();
    setContext((draftCtx) => {
      const { r, c } = state;
      updateCell(
        draftCtx,
        r,
        c,
        null,
        textEntry(draftCtx, r, c, value),
        refs.canvas.current?.getContext("2d") ?? undefined
      );
    });
    refs.cellInput.current?.focus();
  };

  return (
    <div
      ref={listRef}
      className="fortune-pick-list"
      role="listbox"
      tabIndex={-1}
      aria-activedescendant={`fortune-pick-list-${active}`}
      style={{ left: state.left, top: state.top, minWidth: state.minWidth }}
      onMouseDown={(e) => e.stopPropagation()}
      onScroll={(e) => setScrollTop(e.currentTarget.scrollTop)}
      onKeyDown={(e) => {
        e.stopPropagation();
        if (e.key === "ArrowDown") {
          e.preventDefault();
          setActive((i) => Math.min(state.values.length - 1, i + 1));
        } else if (e.key === "ArrowUp") {
          e.preventDefault();
          setActive((i) => Math.max(0, i - 1));
        } else if (e.key === "Home") {
          e.preventDefault();
          setActive(0);
        } else if (e.key === "End") {
          e.preventDefault();
          setActive(state.values.length - 1);
        } else if (e.key === "Enter" || e.key === "Tab") {
          e.preventDefault();
          choose(state.values[active]);
        } else if (e.key === "Escape") {
          e.preventDefault();
          onClose();
          refs.cellInput.current?.focus();
        }
      }}
    >
      <div
        role="presentation"
        style={{
          paddingTop: first * ROW_HEIGHT,
          paddingBottom: (count - first - visible.length) * ROW_HEIGHT,
        }}
      >
        {visible.map((v, offset) => {
          const i = first + offset;
          return (
            <div
              key={v}
              id={`fortune-pick-list-${i}`}
              data-index={i}
              role="option"
              aria-selected={i === active}
              aria-setsize={count}
              aria-posinset={i + 1}
              className={`fortune-pick-list-item${
                i === active ? " fortune-pick-list-item-active" : ""
              }`}
              onMouseMove={() => setActive(i)}
              onClick={() => choose(v)}
            >
              {v}
            </div>
          );
        })}
      </div>
    </div>
  );
};

export default PickList;
