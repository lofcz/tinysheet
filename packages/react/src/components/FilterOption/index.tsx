import {
  createFilterOptions,
  fixColumnStyleOverflowInFreeze,
  fixRowStyleOverflowInFreeze,
  getOutlineGutterSize,
  getSheetIndex,
  indexToColumnChar,
  peekCell,
  showsFilterButton,
  tableToolsLocale,
} from "@lofcz/tinysheet-core";
import _ from "lodash";
import React, { useCallback, useContext, useEffect } from "react";
import WorkbookContext from "../../context";
import SVGIcon from "../SVGIcon";

const FilterOptions: React.FC = () => {
  const { context, setContext, refs } = useContext(WorkbookContext);
  const {
    filterOptions,
    currentSheetId,
    filter,
    visibledatarow,
    visibledatacolumn,
  } = context;
  const sheetIndex = getSheetIndex(context, context.currentSheetId);
  const { filter_select, data } = context.luckysheetfile[sheetIndex!];
  const tableText = tableToolsLocale(context);

  useEffect(() => {
    setContext((draftCtx) => {
      const sheetIdx = getSheetIndex(draftCtx, draftCtx.currentSheetId);
      if (sheetIdx == null) return;
      draftCtx.luckysheet_filter_save =
        draftCtx.luckysheetfile[sheetIdx].filter_select;
      draftCtx.filter = draftCtx.luckysheetfile[sheetIdx].filter || {};
      createFilterOptions(draftCtx, draftCtx.luckysheet_filter_save, undefined);
    });
  }, [
    visibledatarow,
    visibledatacolumn,
    setContext,
    currentSheetId,
    filter_select,
  ]);

  const showFilterContextMenu = useCallback(
    (
      v: {
        col: number;
        left: number;
        top: number;
      },
      i: number
    ) => {
      if (filterOptions == null) return;
      setContext((draftCtx) => {
        if (
          draftCtx.filterContextMenu?.col === filterOptions.startCol + i &&
          !draftCtx.filterScope
        )
          return;
        // the menu acts on the sheet autofilter (not a table's filter)
        draftCtx.filterScope = undefined;
        // the outline gutters shift the sheet area right / down
        const outline = getOutlineGutterSize(draftCtx);
        draftCtx.filterContextMenu = {
          x:
            v.left +
            outline.left +
            draftCtx.rowHeaderWidth -
            refs.scrollbarX.current!.scrollLeft,
          y:
            v.top +
            23 +
            outline.top +
            draftCtx.toolbarHeight +
            draftCtx.calculatebarHeight +
            draftCtx.columnHeaderHeight -
            refs.scrollbarY.current!.scrollTop,
          col: filterOptions.startCol + i,
          startRow: filterOptions.startRow,
          endRow: filterOptions.endRow,
          startCol: filterOptions.startCol,
          endCol: filterOptions.endCol,
          hiddenRows: _.keys(draftCtx.filter[i]?.rowhidden).map((r) =>
            parseInt(r, 10)
          ),
          listBoxMaxHeight: 400,
        };
      });
    },
    [filterOptions, refs.scrollbarX, refs.scrollbarY, setContext]
  );

  if (filterOptions == null) return <div />;
  const freeze = refs.globalCache.freezen?.[context.currentSheetId];
  const rowStyle = fixRowStyleOverflowInFreeze(
    context,
    filterOptions.startRow,
    filterOptions.startRow,
    freeze
  );
  const headerHidden =
    context.config?.rowhidden?.[filterOptions.startRow] != null;

  return (
    <>
      <div
        id="luckysheet-filter-selected-sheet"
        className="luckysheet-cell-selected luckysheet-filter-selected"
        style={_.assign(
          {
            left: filterOptions.left,
            width: filterOptions.width,
            top: filterOptions.top,
            height: filterOptions.height,
            display: "block",
          },
          fixRowStyleOverflowInFreeze(
            context,
            filterOptions.startRow,
            filterOptions.endRow,
            freeze
          ),
          fixColumnStyleOverflowInFreeze(
            context,
            filterOptions.startCol,
            filterOptions.endCol,
            freeze
          )
        )}
      />
      {filterOptions.items.map((v, i) => {
        if (
          headerHidden ||
          context.config?.colhidden?.[v.col] != null ||
          (filter_select && !showsFilterButton(filter_select, v.col))
        ) {
          return null;
        }
        const active = filter[i] != null;
        const colStyle = fixColumnStyleOverflowInFreeze(
          context,
          v.col,
          v.col,
          freeze
        );
        const colStart = v.col > 0 ? visibledatacolumn[v.col - 1] : 0;
        const left =
          colStyle.left != null
            ? colStyle.left + visibledatacolumn[v.col] - colStart - 20
            : v.left;
        const top = rowStyle.top ?? v.top;
        const header = peekCell(data, filterOptions.startRow, v.col);
        const open = () => showFilterContextMenu({ ...v, left, top }, i);

        return (
          <div
            key={v.col}
            role="button"
            tabIndex={0}
            aria-label={tableText.filterColumn.replace("{column}", () =>
              String(header?.m ?? header?.v ?? indexToColumnChar(v.col))
            )}
            aria-pressed={active}
            onMouseDown={(e) => e.stopPropagation()}
            onClick={(e) => {
              e.stopPropagation();
              open();
            }}
            onDoubleClick={(e) => e.stopPropagation()}
            onKeyDown={(e) => {
              if (e.key !== "Enter" && e.key !== " ") return;
              e.preventDefault();
              e.stopPropagation();
              open();
            }}
            style={{ left, top, display: rowStyle.display ?? colStyle.display }}
            className={`luckysheet-filter-options${
              active ? " luckysheet-filter-options-active" : ""
            }`}
          >
            {active ? (
              <SVGIcon
                name="filter-fill-white"
                style={{ width: 15, height: 15 }}
              />
            ) : (
              <div className="caret down" />
            )}
          </div>
        );
      })}
    </>
  );
};

export default FilterOptions;
