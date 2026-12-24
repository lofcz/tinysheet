import {
  colLocation,
  colLocationByIndex,
  handleColSizeHandleMouseDown,
  handleColumnHeaderMouseDown,
  handleContextMenu,
  checkProtection,
  isAllowEdit,
  fixColumnStyleOverflowInFreeze,
  handleColFreezeHandleMouseDown,
  getSheetIndex,
  getFrozenHandleLeft,
  getGridPoint,
  borderIndexAt,
  isHiddenAt,
  autofitColumns,
  getAutofitTargets,
} from "@lofcz/tinysheet-core";
import _ from "lodash";
import React, {
  useContext,
  useState,
  useRef,
  useCallback,
  useEffect,
} from "react";
import WorkbookContext from "../../context";
import SVGIcon from "../SVGIcon";
import { drawnSpans, joinSpans } from "./spans";

/** The resize handle: 8px, centred on the border (see borderIndexAt). */
const HANDLE_SIZE = 8;
const COL_HANDLE_OFFSET = 5;

const ColumnHeader: React.FC = () => {
  const { context, setContext, settings, refs } = useContext(WorkbookContext);
  const containerRef = useRef<HTMLDivElement>(null);
  const colChangeSizeRef = useRef<HTMLDivElement>(null);
  const [hoverLocation, setHoverLocation] = useState({
    col: -1,
    col_pre: -1,
    col_index: -1,
  });
  // the column border under the pointer (either side of it): what the
  // resize handle drags
  const [border, setBorder] = useState({ index: -1, inFreeze: false });
  const [selectedLocation, setSelectedLocation] = useState<
    { col: number; col_pre: number; c1: number; c2: number }[]
  >([]);
  const allowEditRef = useRef<boolean>(true);
  const editableColumns = useRef<{
    sheet?: unknown;
    config?: unknown;
    allowEdit?: boolean;
    columns: Map<number, boolean>;
  }>({ columns: new Map() });
  const freezeHandleLeft = getFrozenHandleLeft(context);

  const onMouseMove = useCallback(
    (e: React.MouseEvent<HTMLDivElement, MouseEvent>) => {
      if (context.luckysheet_cols_change_size) {
        return;
      }
      // columns are where the cells are (the header is 1px off them)
      const { x, inVerticalFreeze } = getGridPoint(
        context,
        refs.globalCache.freezen?.[context.currentSheetId],
        e,
        refs.cellArea.current!
      );
      const col_location = colLocation(x, context.visibledatacolumn);
      const [col_pre, col, col_index] = col_location;
      if (col_index !== hoverLocation.col_index) {
        setHoverLocation({ col_pre, col, col_index });
      }
      const index = borderIndexAt(context.visibledatacolumn, x);
      if (index !== border.index || inVerticalFreeze !== border.inFreeze) {
        setBorder({ index, inFreeze: inVerticalFreeze });
      }
      // reads the whole column of a protected sheet: once, until it changes
      const sheet = _.find(context.luckysheetfile, {
        id: context.currentSheetId,
      });
      if (!sheet?.data) return;
      const known = editableColumns.current;
      if (
        known.sheet !== sheet ||
        known.config !== context.config ||
        known.allowEdit !== context.allowEdit
      ) {
        known.sheet = sheet;
        known.config = context.config;
        known.allowEdit = context.allowEdit;
        known.columns.clear();
      }
      if (!known.columns.has(col_index)) {
        known.columns.set(
          col_index,
          isAllowEdit(context, [
            {
              row: [0, sheet.data.length - 1],
              column: [col_index, col_index],
            },
          ])
        );
      }
      allowEditRef.current = known.columns.get(col_index)!;
    },
    [
      context,
      hoverLocation.col_index,
      border,
      refs.globalCache.freezen,
      refs.cellArea,
    ]
  );

  const startResize = useCallback(
    (nativeEvent: MouseEvent, index: number) =>
      setContext((draftCtx) => {
        handleColSizeHandleMouseDown(
          draftCtx,
          refs.globalCache,
          nativeEvent,
          containerRef.current!,
          refs.workbookContainer.current!,
          refs.cellArea.current!,
          index
        );
      }),
    [refs.cellArea, refs.globalCache, refs.workbookContainer, setContext]
  );

  const onMouseDown = useCallback(
    (e: React.MouseEvent<HTMLDivElement, MouseEvent>) => {
      const { nativeEvent } = e;
      // the pointer may press a border before its handle is drawn
      const { x, inVerticalFreeze } = getGridPoint(
        context,
        refs.globalCache.freezen?.[context.currentSheetId],
        e,
        refs.cellArea.current!
      );
      const index = borderIndexAt(context.visibledatacolumn, x);
      if (e.button === 0 && index >= 0) {
        setBorder({ index, inFreeze: inVerticalFreeze });
        startResize(nativeEvent, index);
        return;
      }
      setContext((draftCtx) => {
        handleColumnHeaderMouseDown(
          draftCtx,
          refs.globalCache,
          nativeEvent,
          // hit-tested against the cells' columns
          refs.cellArea.current!,
          refs.cellInput.current!,
          refs.fxInput.current!
        );
      });
    },
    [
      context,
      refs.globalCache,
      refs.cellArea,
      refs.cellInput,
      refs.fxInput,
      setContext,
      startResize,
    ]
  );

  const onMouseLeave = useCallback(() => {
    if (context.luckysheet_cols_change_size) {
      return;
    }
    setHoverLocation({ col: -1, col_pre: -1, col_index: -1 });
    setBorder({ index: -1, inFreeze: false });
  }, [context.luckysheet_cols_change_size]);

  const onColSizeHandleMouseDown = useCallback(
    (e: React.MouseEvent<HTMLDivElement, MouseEvent>) => {
      // the other buttons are for the header below
      if (e.button !== 0) return;
      startResize(e.nativeEvent, border.index);
      e.stopPropagation();
    },
    [border.index, startResize]
  );

  // double-click a column border: autofit (every selected column when the
  // border belongs to the selection)
  const onColumnSizeHandleDoubleClick = useCallback(
    (e: React.MouseEvent<HTMLDivElement, MouseEvent>) => {
      e.stopPropagation();
      const { index } = border;
      if (index < 0) return;
      setContext((draftCtx) => {
        if (draftCtx.allowEdit === false) return;
        if (!checkProtection(draftCtx, "formatColumns")) return;
        // on the double line of a hidden column: unhide it and fit it
        if (isHiddenAt(draftCtx.visibledatacolumn, index)) {
          delete draftCtx.config.colhidden?.[index];
          const i = getSheetIndex(draftCtx, draftCtx.currentSheetId);
          if (i != null) draftCtx.luckysheetfile[i].config = draftCtx.config;
          autofitColumns(draftCtx, [index]);
          return;
        }
        autofitColumns(draftCtx, getAutofitTargets(draftCtx, "column", index));
      });
    },
    [border, setContext]
  );

  const onColFreezeHandleMouseDown = useCallback(
    (e: React.MouseEvent<HTMLDivElement, MouseEvent>) => {
      const { nativeEvent } = e;
      setContext((draftCtx) => {
        handleColFreezeHandleMouseDown(
          draftCtx,
          refs.globalCache,
          nativeEvent,
          containerRef.current!,
          refs.workbookContainer.current!,
          refs.cellArea.current!
        );
      });
      e.stopPropagation();
    },
    [refs.cellArea, refs.globalCache, refs.workbookContainer, setContext]
  );

  const onContextMenu = useCallback(
    (e: React.MouseEvent<HTMLDivElement, MouseEvent>) => {
      const { nativeEvent } = e;
      setContext((draftCtx) => {
        handleContextMenu(
          draftCtx,
          settings,
          nativeEvent,
          refs.workbookContainer.current!,
          refs.cellArea.current!,
          "columnHeader"
        );
      });
    },
    [refs.workbookContainer, setContext, settings, refs.cellArea]
  );

  useEffect(() => {
    const s = context.luckysheet_select_save;
    if (_.isNil(s)) return;

    const selects: { col: number; col_pre: number; c1: number; c2: number }[] =
      [];
    joinSpans(s.map(({ column }) => column)).forEach(([c1, c2]) => {
      const col = colLocationByIndex(c2, context.visibledatacolumn)[1];
      const col_pre = colLocationByIndex(c1, context.visibledatacolumn)[0];
      if (_.isNumber(col) && _.isNumber(col_pre)) {
        selects.push({ col, col_pre, c1, c2 });
      }
    });
    setSelectedLocation(selects);
  }, [context.luckysheet_select_save, context.visibledatacolumn]);

  useEffect(() => {
    containerRef.current!.scrollLeft = context.scrollLeft;
  }, [context.scrollLeft]);

  return (
    <div
      ref={containerRef}
      className="fortune-col-header"
      style={{
        height: context.columnHeaderHeight - 1,
      }}
      onMouseMove={onMouseMove}
      onMouseDown={onMouseDown}
      onMouseLeave={onMouseLeave}
      onContextMenu={onContextMenu}
    >
      <div
        className="fortune-cols-freeze-handle"
        onMouseDown={onColFreezeHandleMouseDown}
        style={{
          left: freezeHandleLeft || 0,
        }}
      />
      <div
        className="fortune-cols-change-size"
        ref={colChangeSizeRef}
        id="fortune-cols-change-size"
        onMouseDown={onColSizeHandleMouseDown}
        onDoubleClick={onColumnSizeHandleDoubleClick}
        style={{
          // straddles the border, 4px each side like the hover test (the
          // header starts 1px right of the cells)
          left:
            (context.visibledatacolumn[border.index] ?? 0) -
            COL_HANDLE_OFFSET +
            (border.inFreeze ? context.scrollLeft : 0),
          width: HANDLE_SIZE,
          display:
            border.index >= 0 || context.luckysheet_cols_change_size
              ? "block"
              : "none",
          opacity: context.luckysheet_cols_change_size ? 1 : 0,
          // the double line of a hidden column (Excel's split cursor)
          cursor: isHiddenAt(context.visibledatacolumn, border.index)
            ? "col-resize"
            : undefined,
        }}
      />
      {!context.luckysheet_cols_change_size && hoverLocation.col_index >= 0 ? (
        <div
          className="fortune-col-header-hover"
          style={_.assign(
            {
              left: hoverLocation.col_pre,
              width: hoverLocation.col - hoverLocation.col_pre - 1,
              display: "block",
            },
            fixColumnStyleOverflowInFreeze(
              context,
              hoverLocation.col_index,
              hoverLocation.col_index,
              refs.globalCache.freezen?.[context.currentSheetId]
            )
          )}
        >
          {allowEditRef.current && (
            <span
              className="header-arrow"
              onClick={(e) => {
                const arrow = e.currentTarget.getBoundingClientRect();
                const wb =
                  refs.workbookContainer.current!.getBoundingClientRect();
                setContext((ctx) => {
                  ctx.contextMenu = {
                    x: arrow.left - wb.left,
                    y: arrow.bottom - wb.top,
                    headerMenu: true,
                  };
                });
              }}
              tabIndex={0}
            >
              <SVGIcon name="headDownArrow" width={12} />
            </span>
          )}
        </div>
      ) : null}
      {drawnSpans(
        context,
        refs.globalCache.freezen?.[context.currentSheetId],
        "column",
        selectedLocation,
        ({ c1, c2 }) => [c1, c2]
      ).map(({ col, col_pre, c1, c2 }, i) => (
        <div
          className="fortune-col-header-selected"
          key={i}
          style={_.assign(
            {
              left: col_pre,
              width: col - col_pre - 1,
              display: "block",
            },
            fixColumnStyleOverflowInFreeze(
              context,
              c1,
              c2,
              refs.globalCache.freezen?.[context.currentSheetId]
            )
          )}
        />
      ))}
      {/* placeholder to overflow the container, making the container scrollable */}
      <div
        className="luckysheet-cols-h-cells luckysheetsheetchange"
        id="luckysheet-cols-h-cells_0"
        style={{ width: context.ch_width, height: 1 }}
      >
        <div className="luckysheet-cols-h-cells-c">
          <div className="luckysheet-grdblkpush" />
        </div>
      </div>
    </div>
  );
};

export default ColumnHeader;
