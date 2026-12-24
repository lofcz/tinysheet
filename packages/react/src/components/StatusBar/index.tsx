import {
  createSelectionStatsTask,
  DEFAULT_STATUS_BAR_STATS,
  emptySelectionStats,
  formatSelectionStat,
  getActiveCellNumberFormat,
  getFlowdata,
  locale,
  SelectionStats,
  STATUS_BAR_STAT_KEYS,
  StatusBarStatKey,
  visibleSelectionStats,
} from "@lofcz/tinysheet-core";
import React, {
  useCallback,
  useContext,
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
} from "react";
import WorkbookContext from "../../context";
import { Check } from "lucide-react";
import EditModeIndicator from "../EditModeIndicator";
import { Icon } from "../ui/icons";
import { getStatusBarItems } from "../../extensions";
import "./index.css";

/** localStorage key for the aggregates the user chose to show. */
export const STATUS_BAR_STORAGE_KEY = "tinysheet.statusBar.stats";

/** Selections up to this many cells are scanned in one go. */
const SYNC_CELL_LIMIT = 100000;
/** Cells scanned per slice for larger selections. */
const CHUNK_CELLS = 200000;
/** Wait for the selection to settle while drag-selecting. */
const DEBOUNCE_MS = 80;

function loadEnabled(): StatusBarStatKey[] {
  try {
    const raw = window.localStorage?.getItem(STATUS_BAR_STORAGE_KEY);
    if (raw) {
      const list = JSON.parse(raw);
      if (Array.isArray(list)) {
        return STATUS_BAR_STAT_KEYS.filter((k) => list.includes(k));
      }
    }
  } catch (e) {
    // unavailable or corrupt storage: fall back to Excel's defaults
  }
  return DEFAULT_STATUS_BAR_STATS;
}

function saveEnabled(list: StatusBarStatKey[]) {
  try {
    window.localStorage?.setItem(STATUS_BAR_STORAGE_KEY, JSON.stringify(list));
  } catch (e) {
    // private mode etc.: the choice lasts for this session only
  }
}

function selectionSize(
  ranges: { row: number[]; column: number[] }[] | undefined,
  rows: number,
  cols: number
) {
  let total = 0;
  (ranges || []).forEach(({ row, column }) => {
    const h = Math.max(0, Math.min(row[1], rows - 1) - row[0] + 1);
    const w = Math.max(0, Math.min(column[1], cols - 1) - column[0] + 1);
    total += h * w;
  });
  return total;
}

type MenuState = { x: number; y: number } | null;

/**
 * Excel-style status bar: selection aggregates (right-click to choose which),
 * formatted like the active cell; click a value to copy it.
 */
const StatusBar: React.FC = () => {
  const { context, refs } = useContext(WorkbookContext);
  const { statusBar } = locale(context);
  const [enabled, setEnabled] = useState<StatusBarStatKey[]>(loadEnabled);
  const [stats, setStats] = useState<SelectionStats>(emptySelectionStats);
  const [calculating, setCalculating] = useState(false);
  const [menu, setMenu] = useState<MenuState>(null);
  const [copied, setCopied] = useState<StatusBarStatKey | null>(null);
  /** Where the "Copied" bubble points (x: centre of the value). */
  const [copiedAt, setCopiedAt] = useState<number>(0);
  const menuRef = useRef<HTMLDivElement>(null);
  const rootRef = useRef<HTMLDivElement>(null);

  const data = getFlowdata(context);
  const { rowhidden, colhidden } = context.config ?? {};
  const selection = context.luckysheet_select_save;
  const numberFormat = getActiveCellNumberFormat(context);

  useEffect(() => {
    let cancelled = false;
    let timer: number | undefined;
    const task = createSelectionStatsTask(data, selection, {
      rowhidden,
      colhidden,
    });
    const size = selectionSize(
      selection,
      data?.length ?? 0,
      data?.[0]?.length ?? 0
    );
    const run = () => {
      if (cancelled) return;
      if (task.step(CHUNK_CELLS)) {
        setStats(task.result());
        setCalculating(false);
      } else {
        setCalculating(true);
        timer = window.setTimeout(run, 0);
      }
    };
    timer = window.setTimeout(
      () => {
        if (size <= SYNC_CELL_LIMIT) task.step(Infinity);
        run();
      },
      // re-scan quickly after edits, debounce drag-selection
      size <= SYNC_CELL_LIMIT ? DEBOUNCE_MS : DEBOUNCE_MS * 2
    );
    return () => {
      cancelled = true;
      window.clearTimeout(timer);
    };
  }, [data, selection, rowhidden, colhidden]);

  useEffect(() => {
    if (!copied) return undefined;
    const id = window.setTimeout(() => setCopied(null), 1200);
    return () => window.clearTimeout(id);
  }, [copied]);

  // keep the menu inside the window
  useLayoutEffect(() => {
    const el = menuRef.current;
    if (!menu || !el) return;
    const { width } = el.getBoundingClientRect();
    const max = window.innerWidth - width - 4;
    if (menu.x > max) el.style.left = `${Math.max(4, max)}px`;
  }, [menu]);

  useEffect(() => {
    if (!menu) return undefined;
    // capture phase: panes and popovers keep their events to themselves
    const onKey = (e: KeyboardEvent) => {
      if (e.key !== "Escape") return;
      e.preventDefault();
      e.stopPropagation();
      setMenu(null);
      refs.cellInput.current?.focus({ preventScroll: true });
    };
    const onDown = (e: MouseEvent) => {
      if (!menuRef.current?.contains(e.target as Node)) setMenu(null);
    };
    document.addEventListener("keydown", onKey, true);
    document.addEventListener("mousedown", onDown, true);
    menuRef.current
      ?.querySelector<HTMLElement>(".fortune-status-bar-menu-item")
      ?.focus();
    return () => {
      document.removeEventListener("keydown", onKey, true);
      document.removeEventListener("mousedown", onDown, true);
    };
  }, [menu, refs.cellInput]);

  const toggle = useCallback((key: StatusBarStatKey) => {
    setEnabled((prev) => {
      const next = prev.includes(key)
        ? prev.filter((k) => k !== key)
        : STATUS_BAR_STAT_KEYS.filter((k) => k === key || prev.includes(k));
      saveEnabled(next);
      return next;
    });
  }, []);

  const copy = useCallback((key: StatusBarStatKey, text: string) => {
    const item = rootRef.current?.querySelector<HTMLElement>(
      `.fortune-status-bar-item[data-stat="${key}"]`
    );
    const root = rootRef.current?.getBoundingClientRect();
    const rect = item?.getBoundingClientRect();
    if (root && rect) setCopiedAt(rect.left + rect.width / 2 - root.left);
    const done = () => setCopied(key);
    try {
      const p = navigator.clipboard?.writeText(text);
      if (p) p.then(done, () => {});
      else done();
    } catch (e) {
      // clipboard blocked
    }
  }, []);

  const shown = calculating ? [] : visibleSelectionStats(stats, enabled);
  const allVisible = visibleSelectionStats(stats, STATUS_BAR_STAT_KEYS);

  return (
    <div
      ref={rootRef}
      className="fortune-stat-area fortune-status-bar"
      onContextMenu={(e) => {
        e.preventDefault();
        e.stopPropagation();
        // above the bottom bar, like Excel's menu over its status bar
        const pane = e.currentTarget.closest(".fortune-bottom-pane");
        const top = pane?.getBoundingClientRect().top;
        setMenu({
          x: e.clientX,
          y: top != null ? Math.min(e.clientY, top - 6) : e.clientY,
        });
      }}
    >
      {/* left side: mode indicator (Ready / Enter / Edit / Point) */}
      <div className="fortune-status-bar-left">
        <EditModeIndicator />
        {context.recalcProgress !== undefined && (
          <span
            className="fortune-status-bar-recalc"
            role="status"
            aria-live="polite"
          >
            {statusBar.recalculating.replace(
              "{0}",
              String(Math.floor(context.recalcProgress * 100))
            )}
          </span>
        )}
        {/* items registered by features (extensions.tsx) */}
        {getStatusBarItems().map(({ key, Component }) => (
          <Component key={key} />
        ))}
      </div>
      <div
        className="fortune-status-bar-stats"
        role="status"
        aria-live="polite"
      >
        {calculating && (
          <span className="fortune-status-bar-calculating">
            {statusBar.calculating}
          </span>
        )}
        {shown.map((key, i) => {
          const text = formatSelectionStat(key, stats, numberFormat);
          return (
            <button
              type="button"
              key={key}
              className="fortune-status-bar-item"
              data-stat={key}
              // laid out right to left: when the bar is too narrow, the
              // first aggregates wrap out of sight and Sum stays (CSS)
              style={{ order: shown.length - i }}
              title={copied === key ? statusBar.copied : statusBar.clickToCopy}
              // the mouse leaves the keyboard with the grid
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => copy(key, text)}
            >
              <span className="fortune-status-bar-label">
                {statusBar[key]}:
              </span>{" "}
              <span className="fortune-status-bar-value">{text}</span>
            </button>
          );
        })}
      </div>
      {copied && shown.includes(copied) && (
        <span
          className="fortune-status-bar-copied"
          role="status"
          style={{ left: copiedAt }}
        >
          {statusBar.copied}
        </span>
      )}
      {menu && (
        <div
          ref={menuRef}
          className="fortune-status-bar-menu"
          role="menu"
          aria-label={statusBar.customize}
          style={{ left: menu.x, bottom: window.innerHeight - menu.y }}
        >
          <div className="fortune-status-bar-menu-title">
            {statusBar.customize}
          </div>
          {STATUS_BAR_STAT_KEYS.map((key) => {
            const checked = enabled.includes(key);
            return (
              <div
                key={key}
                role="menuitemcheckbox"
                aria-checked={checked}
                tabIndex={0}
                className="fortune-status-bar-menu-item"
                data-stat={key}
                onClick={() => toggle(key)}
                onKeyDown={(e) => {
                  if (e.key === "Enter" || e.key === " ") {
                    e.preventDefault();
                    toggle(key);
                  } else if (e.key === "ArrowDown" || e.key === "ArrowUp") {
                    e.preventDefault();
                    const el = e.currentTarget;
                    const next =
                      e.key === "ArrowDown"
                        ? el.nextElementSibling
                        : el.previousElementSibling;
                    if (
                      next instanceof HTMLElement &&
                      next.classList.contains("fortune-status-bar-menu-item")
                    ) {
                      next.focus();
                    }
                  }
                }}
              >
                <span className="fortune-status-bar-check" aria-hidden="true">
                  {checked && <Icon icon={Check} size={14} strokeWidth={2} />}
                </span>
                <span className="fortune-status-bar-menu-label">
                  {statusBar[key]}
                </span>
                <span className="fortune-status-bar-menu-value">
                  {allVisible.includes(key)
                    ? formatSelectionStat(key, stats, numberFormat)
                    : ""}
                </span>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
};

export default StatusBar;
