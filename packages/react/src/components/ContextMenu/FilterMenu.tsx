import {
  applyFilterCondition,
  clearColumnFilter,
  clearFilter,
  dataToolsLocale,
  DATE_PERIODS,
  FilterCondition,
  FilterOperator,
  formatLocaleText,
  getColumnFilterCondition,
  getFilterColumnKind,
  getFlowdata,
  locale,
  getFilterColumnValues,
  getFilterColumnColors,
  orderbydatafiler,
  saveFilter,
  FilterValue,
  FilterDate,
  FilterColor,
  FilterIcon,
  Context,
} from "@lofcz/tinysheet-core";
import React, {
  useCallback,
  useContext,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
} from "react";
import _ from "lodash";
import { produce } from "immer";
import WorkbookContext from "../../context";
import Divider from "./Divider";
import { IconCanvas } from "../ConditionFormat/previews";
import FilterValueList, { findFilterValues } from "./FilterValueList";
import Menu from "./Menu";
import {
  ArrowDownAZ,
  ArrowDownZA,
  ChevronRight,
  FunnelX,
  ListFilter,
  PaintBucket,
  Search,
} from "lucide-react";
import { Icon, LucideIcon } from "../ui";
import { useAlert } from "../../hooks/useAlert";
import { useDialog } from "../../hooks/useDialog";
import {
  CustomFilterDialog,
  Top10Dialog,
} from "../FilterOption/ConditionDialogs";
import "../FilterOption/index.css";

/** 16px lucide icon in the icon column of a filter menu row. */
const FilterMenuIcon: React.FC<{ icon: LucideIcon }> = ({ icon }) => (
  <span className="fortune-filter-menu-icon">
    <Icon icon={icon} />
  </span>
);

const FilterMenuChevron: React.FC = () => (
  <ChevronRight
    className="fortune-filter-menu-chevron"
    size={14}
    strokeWidth={1.75}
    aria-hidden
  />
);

const MENU_ITEMS =
  ".luckysheet-cols-menuitem, .fortune-filter-period, .item input";

/** Beside its menu item and inside the window; undefined until measured. */
function useSubMenuPosition(
  open: boolean,
  item: React.RefObject<HTMLDivElement | null>,
  menu: React.RefObject<HTMLDivElement | null>,
  container: React.RefObject<HTMLDivElement | null>,
  content: unknown
) {
  const [position, setPosition] = useState<{ left: number; top: number }>();
  useLayoutEffect(() => {
    const itemRect = item.current?.getBoundingClientRect();
    const menuRect = menu.current?.getBoundingClientRect();
    if (!open || !itemRect || !menuRect) return;
    // the menus are placed in the workbook container, not in the window
    const origin = container.current?.getBoundingClientRect();
    let left = itemRect.right;
    if (left + menuRect.width > window.innerWidth) {
      left = Math.max(0, itemRect.left - menuRect.width);
    }
    const top = Math.max(
      0,
      Math.min(itemRect.top - 5, window.innerHeight - menuRect.height)
    );
    setPosition({
      left: left - (origin?.left ?? 0),
      top: top - (origin?.top ?? 0),
    });
  }, [open, item, menu, container, content]);
  return position;
}

const FilterMenu: React.FC = () => {
  const { context, setContext, settings, refs } = useContext(WorkbookContext);
  const containerRef = useRef<HTMLDivElement>(null);
  const contextRef = useRef<Context>(context);
  const byColorMenuRef = useRef<HTMLDivElement>(null);
  const subMenuRef = useRef<HTMLDivElement>(null);
  const condMenuRef = useRef<HTMLDivElement>(null);
  const { filterContextMenu } = context;
  const { startRow, startCol, endRow, endCol, col, listBoxMaxHeight } =
    filterContextMenu || {
      startRow: null,
      startCol: null,
      endRow: null,
      endCol: null,
      col: null,
      listBoxMaxHeight: 400,
    };
  const { filter } = locale(context);
  const [data, setData] = useState<{
    dates: FilterDate[];
    dateRowMap: Record<string, number[]>;
    values: FilterValue[];
    valueRowMap: Record<string, number[]>;
    visibleRows: number[];
    flattenValues: string[];
  }>({
    dates: [],
    dateRowMap: {},
    values: [],
    valueRowMap: {},
    visibleRows: [],
    flattenValues: [],
  });
  const [datesUncheck, setDatesUncheck] = useState<Set<string>>(
    () => new Set()
  );
  const [valuesUncheck, setValuesUncheck] = useState<Set<string>>(
    () => new Set()
  );
  const hiddenRows = useRef<Set<number>>(new Set());
  const [searchText, setSearchText] = useState("");
  const [filterColors, setFilterColors] = useState<{
    bgColors: FilterColor[];
    fcColors: FilterColor[];
    icons: FilterIcon[];
  }>({ bgColors: [], fcColors: [], icons: [] });
  const [showSubMenu, setShowSubMenu] = useState(false);
  const [showCondMenu, setShowCondMenu] = useState(false);
  /** the selection the menu was opened with; an emptied search returns to it */
  const opening = useRef({
    dates: [] as string[],
    values: [] as string[],
    rows: [] as number[],
  });
  const found = useMemo(
    () => findFilterValues(data.dates, data.values, searchText),
    [data, searchText]
  );
  const byCondMenuRef = useRef<HTMLDivElement>(null);
  const mouseHoverCondMenu = useRef<boolean>(false);
  const { showDialog } = useDialog();
  const tools = dataToolsLocale(context).filter;
  const { showAlert } = useAlert();
  const mouseHoverSubMenu = useRef<boolean>(false);
  contextRef.current = context;

  const close = useCallback(() => {
    setContext((ctx) => {
      ctx.filterContextMenu = undefined;
    });
  }, [setContext]);
  /** Runs a command of the menu, closes it and goes back to the grid. */
  const finish = useCallback(
    (command?: (ctx: Context) => void) => {
      setContext((ctx) => {
        command?.(ctx);
        ctx.filterContextMenu = undefined;
      });
      refs.cellInput.current?.focus({ preventScroll: true });
    },
    [refs.cellInput, setContext]
  );

  // clicks in the menu or its submenus (rendered beside it) keep it open;
  // Escape and a resized window close it
  const filterMenuOpen = context.filterContextMenu != null;
  useEffect(() => {
    if (!filterMenuOpen) return undefined;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key !== "Escape" || e.defaultPrevented) return;
      // a dialog opened from the menu (Custom Filter…) closes first
      if ((e.target as Element | null)?.closest?.('[role="dialog"]')) return;
      e.preventDefault();
      e.stopPropagation();
      finish();
    };
    document.addEventListener("keydown", onKeyDown, true);
    window.addEventListener("resize", close);
    return () => {
      document.removeEventListener("keydown", onKeyDown, true);
      window.removeEventListener("resize", close);
    };
  }, [filterMenuOpen, close, finish]);

  useEffect(() => {
    containerRef.current
      ?.querySelector<HTMLElement>(".luckysheet-cols-menuitem")
      ?.focus({ preventScroll: true });
  }, []);

  useEffect(() => {
    if (!filterMenuOpen) return undefined;
    const onMouseDown = (e: MouseEvent) => {
      const target = e.target as Node;
      if (
        containerRef.current?.contains(target) ||
        subMenuRef.current?.contains(target) ||
        condMenuRef.current?.contains(target)
      ) {
        return;
      }
      close();
    };
    document.addEventListener("mousedown", onMouseDown);
    return () => document.removeEventListener("mousedown", onMouseDown);
  }, [close, filterMenuOpen]);

  const setHidden = useCallback((rows: number[], hidden: boolean) => {
    rows.forEach((row) => {
      if (hidden) hiddenRows.current.add(row);
      else hiddenRows.current.delete(row);
    });
  }, []);

  /** Ticks exactly the values found (null: all of them). */
  const tickFound = useCallback(
    (result: ReturnType<typeof findFilterValues>) => {
      const dates = result
        ? Object.keys(data.dateRowMap).filter((key) => !result.dates.has(key))
        : [];
      const values = result
        ? Object.keys(data.valueRowMap).filter((key) => !result.values.has(key))
        : [];
      hiddenRows.current = new Set();
      dates.forEach((key) => setHidden(data.dateRowMap[key], true));
      values.forEach((key) => setHidden(data.valueRowMap[key], true));
      setDatesUncheck(new Set(dates));
      setValuesUncheck(new Set(values));
    },
    [data, setHidden]
  );

  const search = useCallback(
    (text: string) => {
      setSearchText(text);
      const result = findFilterValues(data.dates, data.values, text);
      if (result) {
        tickFound(result);
        return;
      }
      hiddenRows.current = new Set(opening.current.rows);
      setDatesUncheck(new Set(opening.current.dates));
      setValuesUncheck(new Set(opening.current.values));
    },
    [data, tickFound]
  );

  const selectAll = useCallback(() => tickFound(found), [found, tickFound]);

  const clearAll = useCallback(() => {
    setDatesUncheck(new Set(Object.keys(data.dateRowMap)));
    setValuesUncheck(new Set(Object.keys(data.valueRowMap)));
    hiddenRows.current = new Set(data.visibleRows);
  }, [data]);

  const inverseSelect = useCallback(() => {
    const invert = (
      rowMap: Record<string, number[]>,
      unticked: Set<string>,
      shown?: Set<string>
    ) => {
      const next = new Set(unticked);
      Object.keys(rowMap).forEach((key) => {
        if (shown && !shown.has(key)) return;
        if (next.has(key)) next.delete(key);
        else next.add(key);
        setHidden(rowMap[key], next.has(key));
      });
      return next;
    };
    // Rows hidden by this column but excluded by another column stay excluded.
    setDatesUncheck(invert(data.dateRowMap, datesUncheck, found?.dates));
    setValuesUncheck(invert(data.valueRowMap, valuesUncheck, found?.values));
  }, [data, datesUncheck, found, setHidden, valuesUncheck]);

  const onValueChange = useCallback(
    (item: FilterDate | FilterValue, checked: boolean, date: boolean) => {
      // a year or month stands for its days in the list
      const keys = date
        ? (item as FilterDate).dateValues.filter(
            (key) => !found || found.dates.has(key)
          )
        : [item.key];
      const rowMap = date ? data.dateRowMap : data.valueRowMap;
      keys.forEach((key) => setHidden(rowMap[key], !checked));
      const setUnchecked = date ? setDatesUncheck : setValuesUncheck;
      setUnchecked((prev) => {
        const next = new Set(prev);
        keys.forEach((key) => {
          if (checked) next.delete(key);
          else next.add(key);
        });
        return next;
      });
    },
    [data, found, setHidden]
  );

  // as in Excel, a filter that would hide everything can not be confirmed
  const nothingTicked =
    data.visibleRows.length > 0 &&
    datesUncheck.size === Object.keys(data.dateRowMap).length &&
    valuesUncheck.size === Object.keys(data.valueRowMap).length;

  const saveHiddenRows = useCallback(
    (rows: number[]) => {
      if (col == null) return;
      const rowHidden: Record<string, number> = {};
      rows.forEach((row) => {
        rowHidden[row] = 0;
      });
      finish((ctx) =>
        saveFilter(
          ctx,
          rows.length > 0,
          rowHidden,
          { type: "values" },
          startRow,
          endRow,
          col,
          startCol,
          endCol
        )
      );
    },
    [col, endCol, endRow, finish, startCol, startRow]
  );
  const confirmValues = () => {
    if (!nothingTicked) saveHiddenRows([...hiddenRows.current]);
  };

  const onColorSelectChange = useCallback(
    (key: keyof typeof filterColors, index: number, checked: boolean) => {
      setFilterColors(
        produce((draft) => {
          draft[key][index].checked = checked;
        })
      );
    },
    []
  );

  const delayHideSubMenu = useMemo(
    () =>
      _.debounce(() => {
        if (mouseHoverSubMenu.current) return;
        setShowSubMenu(false);
      }, 200),
    []
  );

  const delayHideCondMenu = useMemo(
    () =>
      _.debounce(() => {
        if (mouseHoverCondMenu.current) return;
        setShowCondMenu(false);
      }, 200),
    []
  );

  const columnKind = useMemo(
    () =>
      col == null
        ? "text"
        : getFilterColumnKind(contextRef.current, col, startRow, endRow),
    [col, startRow, endRow]
  );

  const activeCondition =
    col == null ? null : getColumnFilterCondition(context, col);

  const columnTitle = useMemo(() => {
    if (col == null) return "";
    const cell = getFlowdata(contextRef.current)?.[startRow]?.[col];
    const text = cell?.m ?? cell?.v;
    return text == null ? "" : `${text}`;
  }, [col, startRow]);

  const confirmColors = () => {
    if (col == null) return;
    const { bgColors, fcColors, icons } = filterColors;
    const unticked = [bgColors, fcColors, icons].filter((list) =>
      list.some((v) => !v.checked)
    );
    const ticked = <T extends { checked: boolean }>(list: T[]) =>
      list.filter((v) => v.checked);
    const colors = (list: FilterColor[]) => ticked(list).map((v) => v.color);
    // one kind of colour is a condition, which Reapply can run again
    if (unticked.length !== 1)
      saveHiddenRows(unticked.flat().flatMap((v) => (v.checked ? [] : v.rows)));
    else if (unticked[0] === bgColors)
      applyCondition({ type: "cellColor", colors: colors(bgColors) });
    else if (unticked[0] === fcColors)
      applyCondition({ type: "fontColor", colors: colors(fcColors) });
    else
      applyCondition({ type: "icon", icons: ticked(icons).map((v) => v.icon) });
  };

  const applyCondition = useCallback(
    (condition: FilterCondition) => {
      if (col == null) return;
      finish((ctx) => applyFilterCondition(ctx, col, condition));
    },
    [col, finish]
  );

  const openCustomFilter = useCallback(
    (op1?: FilterOperator, op2?: FilterOperator) => {
      if (col == null) return;
      setContext((draftCtx) => {
        draftCtx.filterContextMenu = undefined;
      });
      showDialog(
        <CustomFilterDialog
          col={col}
          startRow={startRow}
          endRow={endRow}
          kind={columnKind}
          op1={op1}
          op2={op2}
        />
      );
    },
    [col, columnKind, endRow, setContext, showDialog, startRow]
  );

  const openTop10 = useCallback(() => {
    if (col == null) return;
    setContext((draftCtx) => {
      draftCtx.filterContextMenu = undefined;
    });
    showDialog(<Top10Dialog col={col} />);
  }, [col, setContext, showDialog]);

  const conditionItems = useMemo(() => {
    type Entry =
      | { key: string; text: string; onClick: () => void; active?: boolean }
      | { key: string; divider: true }
      | {
          key: string;
          grid: {
            key: string;
            text: string;
            onClick: () => void;
            active?: boolean;
          }[];
        };
    const m = tools.menu;
    const custom = (
      key: string,
      op1?: FilterOperator,
      op2?: FilterOperator
    ) => ({
      key,
      text: m[key],
      onClick: () => openCustomFilter(op1, op2),
    });
    const isActive = (cond: Partial<FilterCondition>) =>
      activeCondition != null && _.isMatch(activeCondition, cond);
    const entries: Entry[] = [];
    if (columnKind === "text") {
      entries.push(
        custom("equals", "equals"),
        custom("notEquals", "notEquals"),
        { key: "d1", divider: true },
        custom("beginsWith", "beginsWith"),
        custom("endsWith", "endsWith"),
        { key: "d2", divider: true },
        custom("contains", "contains"),
        custom("notContains", "notContains")
      );
    } else if (columnKind === "number") {
      entries.push(
        custom("equals", "equals"),
        custom("notEquals", "notEquals"),
        { key: "d1", divider: true },
        custom("greaterThan", "greaterThan"),
        custom("greaterOrEqual", "greaterOrEqual"),
        custom("lessThan", "lessThan"),
        custom("lessOrEqual", "lessOrEqual"),
        custom("between", "greaterOrEqual", "lessOrEqual"),
        { key: "d2", divider: true },
        {
          key: "top10",
          text: m.top10,
          onClick: openTop10,
          active: isActive({ type: "top10" }),
        },
        {
          key: "aboveAverage",
          text: m.aboveAverage,
          onClick: () => applyCondition({ type: "average" }),
          active: isActive({ type: "average", below: undefined }),
        },
        {
          key: "belowAverage",
          text: m.belowAverage,
          onClick: () => applyCondition({ type: "average", below: true }),
          active: isActive({ type: "average", below: true }),
        }
      );
    } else {
      entries.push(
        custom("equals", "equals"),
        custom("before", "lessThan"),
        custom("after", "greaterThan"),
        custom("between", "greaterOrEqual", "lessOrEqual"),
        { key: "d1", divider: true },
        ...DATE_PERIODS.map((period) => ({
          key: period,
          text: tools.periods[period],
          onClick: () => applyCondition({ type: "datePeriod", period }),
          active: isActive({ type: "datePeriod", period }),
        })),
        { key: "d2", divider: true },
        { key: "allDates", text: m.allDatesInPeriod, onClick: () => {} },
        {
          key: "periods",
          grid: [
            ...[1, 2, 3, 4].map((n) => ({
              key: `Q${n}`,
              text: formatLocaleText(tools.quarter, { n }),
              onClick: () =>
                applyCondition({ type: "datePeriod", period: `Q${n}` as any }),
              active: isActive({ type: "datePeriod", period: `Q${n}` as any }),
            })),
            ...tools.months.map((name, i) => ({
              key: `M${i + 1}`,
              text: name,
              onClick: () =>
                applyCondition({
                  type: "datePeriod",
                  period: `M${i + 1}` as any,
                }),
              active: isActive({
                type: "datePeriod",
                period: `M${i + 1}` as any,
              }),
            })),
          ],
        }
      );
    }
    entries.push({ key: "d9", divider: true }, custom("customFilter"));
    return entries;
  }, [
    activeCondition,
    applyCondition,
    columnKind,
    openCustomFilter,
    openTop10,
    tools,
  ]);

  const sortData = useCallback(
    (asc: boolean) => {
      if (col == null) return;
      finish((ctx) => {
        const errMsg = orderbydatafiler(
          ctx,
          startRow,
          startCol,
          endRow,
          endCol,
          col,
          asc
        );
        if (errMsg != null) showAlert(errMsg);
      });
    },
    [col, finish, startRow, startCol, endRow, endCol, showAlert]
  );

  const renderColorList = useCallback(
    (
      key: "bgColors" | "fcColors" | "icons",
      title: string,
      items: { name: string; checked: boolean; mark: React.ReactNode }[]
    ) =>
      items.length > 1 ? (
        <div key={key}>
          <div className="title">{title}</div>
          <div className="color-list">
            {items.map((v, i) => (
              <label key={v.name} className="item">
                {v.mark}
                <input
                  className="luckysheet-mousedown-cancel"
                  type="checkbox"
                  aria-label={v.name}
                  checked={v.checked}
                  onChange={(e) =>
                    onColorSelectChange(key, i, e.target.checked)
                  }
                />
              </label>
            ))}
          </div>
        </div>
      ) : null,
    [onColorSelectChange]
  );

  useLayoutEffect(() => {
    // re-position the filterContextMenu if it overflows the window
    if (!containerRef.current || !filterContextMenu) {
      return;
    }
    const winH = window.innerHeight;
    const winW = window.innerWidth;
    const rect = containerRef.current.getBoundingClientRect();
    const workbookRect =
      refs.workbookContainer.current?.getBoundingClientRect();
    if (!workbookRect) {
      return;
    }
    const menuW = rect.width;

    const menuH = 350;
    // below / right of the filter button; flipped when it does not fit, and
    // kept against the window edge when neither side fits
    const place = (at: number, size: number, offset: number, win: number) => {
      if (offset + at + size <= win) return at;
      if (offset + at - size >= 0) return at - size;
      return Math.max(-offset, win - size - offset);
    };
    const left = place(filterContextMenu.x, menuW, workbookRect.left, winW);
    const top = place(filterContextMenu.y, menuH, workbookRect.top, winH);
    const hasOverflow =
      left !== filterContextMenu.x || top !== filterContextMenu.y;

    let containerH = winH - rect.top - 350;
    if (containerH < 0) {
      containerH = 100;
    }
    // Avoid an update loop when the menu position has not changed.
    if (
      filterContextMenu.x === left &&
      filterContextMenu.y === top &&
      filterContextMenu.listBoxMaxHeight === containerH
    ) {
      return;
    }
    setContext((draftCtx) => {
      if (hasOverflow) {
        _.set(draftCtx, "filterContextMenu.x", left);
        _.set(draftCtx, "filterContextMenu.y", top);
      }
      _.set(draftCtx, "filterContextMenu.listBoxMaxHeight", containerH);
    });
  }, [filterContextMenu, refs.workbookContainer, setContext]);

  const subMenuPos = useSubMenuPosition(
    showSubMenu,
    byColorMenuRef,
    subMenuRef,
    refs.workbookContainer,
    filterColors
  );
  const condMenuPos = useSubMenuPosition(
    showCondMenu,
    byCondMenuRef,
    condMenuRef,
    refs.workbookContainer,
    columnKind
  );

  /** From the keyboard the submenu takes the focus. */
  const openSubMenu = (kind: "color" | "condition", focus: boolean) => {
    const color = kind === "color";
    setShowSubMenu(color);
    setShowCondMenu(!color);
    if (!focus) return;
    window.setTimeout(() => {
      const menu = (color ? subMenuRef : condMenuRef).current;
      menu?.querySelector<HTMLElement>(MENU_ITEMS)?.focus();
    });
  };
  const closeSubMenu = () => {
    const parent = showSubMenu ? byColorMenuRef : byCondMenuRef;
    setShowSubMenu(false);
    setShowCondMenu(false);
    parent.current
      ?.querySelector<HTMLElement>(".luckysheet-cols-menuitem")
      ?.focus();
  };
  /** The items lie in groups; the arrow keys go through the whole menu. */
  const onMenuArrows = (e: React.KeyboardEvent<HTMLDivElement>) => {
    const step = { ArrowDown: 1, ArrowUp: -1 }[e.key];
    const target = e.target as HTMLElement;
    if (!step || !target.matches(MENU_ITEMS)) return;
    const items = [
      ...e.currentTarget.querySelectorAll<HTMLElement>(MENU_ITEMS),
    ].filter((item) => !item.closest(".fortune-filter-menu-disabled"));
    const index = items.indexOf(target);
    e.preventDefault();
    e.stopPropagation();
    items[(index + step + items.length) % items.length]?.focus();
  };
  const onSubMenuKeys = (e: React.KeyboardEvent) => {
    if (e.key !== "ArrowLeft") return;
    e.preventDefault();
    e.stopPropagation();
    closeSubMenu();
  };

  useEffect(() => {
    if (col == null) return;
    setSearchText("");
    setShowSubMenu(false);
    hiddenRows.current = new Set(filterContextMenu?.hiddenRows);
    const res = getFilterColumnValues(
      contextRef.current,
      col,
      startRow,
      endRow,
      startCol
    );
    opening.current = {
      dates: res.datesUncheck,
      values: res.valuesUncheck,
      rows: [...hiddenRows.current],
    };
    setData(_.omit(res, ["datesUncheck", "valuesUncheck"]));
    setDatesUncheck(new Set(res.datesUncheck));
    setValuesUncheck(new Set(res.valuesUncheck));
  }, [
    col,
    endRow,
    startRow,
    startCol,
    hiddenRows,
    filterContextMenu?.hiddenRows,
  ]);

  useEffect(() => {
    if (col == null || !showSubMenu) return;
    setFilterColors(
      getFilterColumnColors(contextRef.current, col, startRow, endRow)
    );
  }, [col, endRow, startRow, showSubMenu]);

  if (filterContextMenu == null) return null;

  return (
    <>
      <div
        role="menu"
        className="fortune-context-menu luckysheet-cols-menu fortune-filter-menu ts-filter-menu"
        id="luckysheet-\${menuid}-menu"
        ref={containerRef}
        style={{ left: filterContextMenu.x, top: filterContextMenu.y }}
        onKeyDownCapture={onMenuArrows}
      >
        {settings.filterContextMenu?.map((name, i) => {
          if (name === "|") {
            return <Divider key={`divider-${i}`} />;
          }
          if (name === "sort-by-asc") {
            return (
              <Menu key={name} onClick={() => sortData(true)}>
                <FilterMenuIcon icon={ArrowDownAZ} />
                {filter.sortByAsc}
              </Menu>
            );
          }
          if (name === "sort-by-desc") {
            return (
              <Menu key={name} onClick={() => sortData(false)}>
                <FilterMenuIcon icon={ArrowDownZA} />
                {filter.sortByDesc}
              </Menu>
            );
          }
          if (name === "filter-by-color") {
            return (
              <div
                key={name}
                ref={byColorMenuRef}
                onMouseEnter={() => openSubMenu("color", false)}
                onMouseLeave={delayHideSubMenu}
                onKeyDown={(e) => {
                  if (e.key !== "ArrowRight") return;
                  e.preventDefault();
                  openSubMenu("color", true);
                }}
              >
                <Menu onClick={(e) => openSubMenu("color", e.detail === 0)}>
                  <div className="filter-bycolor-container">
                    <span>
                      <FilterMenuIcon icon={PaintBucket} />
                      {filter.filterByColor}
                    </span>
                    <FilterMenuChevron />
                  </div>
                </Menu>
              </div>
            );
          }
          if (name === "clear-column-filter") {
            const enabled = activeCondition != null;
            return (
              <div
                key={name}
                className={enabled ? undefined : "fortune-filter-menu-disabled"}
              >
                <Menu
                  onClick={() => {
                    if (!enabled || col == null) return;
                    finish((ctx) => clearColumnFilter(ctx, col));
                  }}
                >
                  <FilterMenuIcon icon={FunnelX} />
                  {formatLocaleText(tools.clearFilterFrom, {
                    column: columnTitle,
                  })}
                </Menu>
              </div>
            );
          }
          if (name === "filter-by-condition") {
            let label = tools.textFilters;
            if (columnKind === "number") label = tools.numberFilters;
            if (columnKind === "date") label = tools.dateFilters;
            return (
              <div
                key={name}
                ref={byCondMenuRef}
                onMouseEnter={() => openSubMenu("condition", false)}
                onMouseLeave={delayHideCondMenu}
                onKeyDown={(e) => {
                  if (e.key !== "ArrowRight") return;
                  e.preventDefault();
                  openSubMenu("condition", true);
                }}
              >
                <Menu onClick={(e) => openSubMenu("condition", e.detail === 0)}>
                  <div className="filter-bycolor-container">
                    <span>
                      <FilterMenuIcon icon={ListFilter} />
                      {activeCondition != null &&
                        activeCondition.type !== "values" && (
                          <span className="fortune-filter-active-dot" />
                        )}
                      {label}
                    </span>
                    <FilterMenuChevron />
                  </div>
                </Menu>
              </div>
            );
          }
          if (name === "filter-by-value") {
            return (
              <div key={name}>
                <div className="fortune-filter-byvalue-title">
                  {filter.filterByValues}
                </div>
                <div className="luckysheet-filter-byvalue">
                  <div className="fortune-menuitem-row byvalue-btn-row">
                    <div>
                      <button
                        type="button"
                        className="fortune-byvalue-btn"
                        onClick={selectAll}
                      >
                        {filter.filterValueByAllBtn}
                      </button>
                      {" - "}
                      <button
                        type="button"
                        className="fortune-byvalue-btn"
                        onClick={clearAll}
                      >
                        {filter.filterValueByClearBtn}
                      </button>
                      {" - "}
                      <button
                        type="button"
                        className="fortune-byvalue-btn"
                        onClick={inverseSelect}
                      >
                        {filter.filterValueByInverseBtn}
                      </button>
                    </div>
                  </div>
                  <div className="filtermenu-input-container">
                    <Search
                      className="fortune-filter-search-icon"
                      size={14}
                      strokeWidth={1.75}
                      aria-hidden
                    />
                    <input
                      aria-label={filter.filterValueByTip}
                      type="text"
                      onKeyDown={(e) => {
                        e.stopPropagation();
                        if (e.key === "Enter" && !e.nativeEvent.isComposing) {
                          e.preventDefault();
                          confirmValues();
                        }
                      }}
                      placeholder={filter.filterValueByTip}
                      className="luckysheet-mousedown-cancel"
                      id="luckysheet-\${menuid}-byvalue-input"
                      value={searchText}
                      onChange={(e) => search(e.target.value)}
                    />
                  </div>
                  <FilterValueList
                    dates={data.dates}
                    values={data.values}
                    datesUncheck={datesUncheck}
                    valuesUncheck={valuesUncheck}
                    search={searchText}
                    maxHeight={listBoxMaxHeight}
                    onChange={onValueChange}
                  />
                </div>
              </div>
            );
          }
          return null;
        })}
        <Divider />
        <div className="fortune-menuitem-row">
          <button
            type="button"
            className="button-basic button-primary ts-btn ts-btn--primary ts-btn--sm"
            disabled={nothingTicked}
            onClick={confirmValues}
          >
            {filter.filterConform}
          </button>
          <button
            type="button"
            className="button-basic button-default ts-btn ts-btn--secondary ts-btn--sm"
            onClick={() => finish()}
          >
            {filter.filterCancel}
          </button>
          <button
            type="button"
            className="button-basic button-danger ts-btn ts-btn--ghost ts-btn--sm"
            onClick={() => finish(clearFilter)}
          >
            {filter.clearFilter}
          </button>
        </div>
      </div>
      {showCondMenu && filterContextMenu != null && (
        <div
          ref={condMenuRef}
          className="luckysheet-filter-bycolor-submenu fortune-filter-condition-submenu"
          role="menu"
          style={condMenuPos}
          onKeyDownCapture={onMenuArrows}
          onKeyDown={onSubMenuKeys}
          onMouseEnter={() => {
            mouseHoverCondMenu.current = true;
          }}
          onMouseLeave={() => {
            mouseHoverCondMenu.current = false;
            setShowCondMenu(false);
          }}
        >
          {conditionItems.map((item) => {
            if ("divider" in item) return <Divider key={item.key} />;
            if ("grid" in item) {
              return (
                <div key={item.key} className="fortune-filter-period-grid">
                  {item.grid.map((g) => (
                    <div
                      key={g.key}
                      role="menuitem"
                      tabIndex={0}
                      className={`fortune-filter-period${
                        g.active ? " active" : ""
                      }`}
                      onClick={g.onClick}
                      onKeyDown={(e) => {
                        if (e.key === "Enter") g.onClick();
                      }}
                    >
                      {g.text}
                    </div>
                  ))}
                </div>
              );
            }
            if (item.key === "allDates") {
              return (
                <div key={item.key} className="fortune-filter-submenu-header">
                  {item.text}
                </div>
              );
            }
            return (
              <Menu key={item.key} onClick={item.onClick}>
                <span
                  className={
                    item.active ? "fortune-filter-condition-active" : undefined
                  }
                >
                  {item.text}
                </span>
              </Menu>
            );
          })}
        </div>
      )}
      {showSubMenu && (
        <div
          ref={subMenuRef}
          className="luckysheet-filter-bycolor-submenu"
          style={subMenuPos}
          onKeyDownCapture={onMenuArrows}
          onKeyDown={onSubMenuKeys}
          onMouseEnter={() => {
            mouseHoverSubMenu.current = true;
          }}
          onMouseLeave={() => {
            mouseHoverSubMenu.current = false;
            setShowSubMenu(false);
          }}
        >
          {filterColors.bgColors.length < 2 &&
          filterColors.fcColors.length < 2 &&
          filterColors.icons.length < 2 ? (
            <div className="one-color-tip">
              {filter.filterContainerOneColorTip}
            </div>
          ) : (
            <>
              {(
                [
                  ["bgColors", filter.filiterByColorTip],
                  ["fcColors", filter.filiterByTextColorTip],
                ] as const
              ).map(([key, title]) =>
                renderColorList(
                  key,
                  title,
                  filterColors[key].map(({ color, checked }) => ({
                    name: color,
                    checked,
                    mark: (
                      <span
                        className="color-label"
                        style={{ backgroundColor: color }}
                      />
                    ),
                  }))
                )
              )}
              {renderColorList(
                "icons",
                filter.filterByIconTip,
                filterColors.icons.map(({ icon, checked }) => ({
                  name: icon
                    ? `${icon.set} ${icon.index + 1}`
                    : filter.noCellIcon,
                  checked,
                  mark: icon ? (
                    <IconCanvas set={icon.set} index={icon.index} />
                  ) : (
                    <span>{filter.noCellIcon}</span>
                  ),
                }))
              )}
              <button
                type="button"
                className="button-basic button-primary ts-btn ts-btn--primary ts-btn--sm"
                onClick={confirmColors}
              >
                {filter.filterConform}
              </button>
            </>
          )}
        </div>
      )}
    </>
  );
};

/** Each opening owns its draft selection and submenu state. */
export default function FilterMenuHost() {
  const { context } = useContext(WorkbookContext);
  return context.filterContextMenu ? <FilterMenu /> : null;
}
