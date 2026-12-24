import {
  rowLocation,
  rowLocationByIndex,
  handleContextMenu,
  handleRowHeaderMouseDown,
  handleRowSizeHandleMouseDown,
  fixRowStyleOverflowInFreeze,
  handleRowFreezeHandleMouseDown,
  getSheetIndex,
  getFrozenHandleTop,
  getGridPoint,
  borderIndexAt,
  isHiddenAt,
  checkProtection,
  autofitRows,
  filterOwnedRows,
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
import { drawnSpans, joinSpans } from "./spans";

/** The resize handle: 8px, centred on the border (see borderIndexAt). */
const HANDLE_SIZE = 8;
const ROW_HANDLE_OFFSET = 2;

const RowHeader: React.FC = () => {
  const { context, setContext, settings, refs } = useContext(WorkbookContext);
  const rowChangeSizeRef = useRef<HTMLDivElement>(null);
  const containerRef = useRef<HTMLDivElement>(null);
  const [hoverLocation, setHoverLocation] = useState({
    row: -1,
    row_pre: -1,
    row_index: -1,
  });
  // the row border under the pointer (either side of it): what the resize
  // handle drags
  const [border, setBorder] = useState({ index: -1, inFreeze: false });
  const [selectedLocation, setSelectedLocation] = useState<
    { row: number; row_pre: number; r1: number; r2: number }[]
  >([]);
  const freezeHandleTop = getFrozenHandleTop(context);

  const onMouseMove = useCallback(
    (e: React.MouseEvent<HTMLDivElement, MouseEvent>) => {
      if (context.luckysheet_rows_change_size) {
        return;
      }
      // rows are where the cells are (the header is offset by its padding)
      const { y, inHorizontalFreeze } = getGridPoint(
        context,
        refs.globalCache.freezen?.[context.currentSheetId],
        e,
        refs.cellArea.current!
      );
      const row_location = rowLocation(y, context.visibledatarow);
      const [row_pre, row, row_index] = row_location;
      if (row_pre !== hoverLocation.row_pre || row !== hoverLocation.row) {
        setHoverLocation({ row_pre, row, row_index });
      }
      const index = borderIndexAt(context.visibledatarow, y);
      if (index !== border.index || inHorizontalFreeze !== border.inFreeze) {
        setBorder({ index, inFreeze: inHorizontalFreeze });
      }
    },
    [
      context,
      hoverLocation.row,
      hoverLocation.row_pre,
      border,
      refs.globalCache.freezen,
      refs.cellArea,
    ]
  );

  const startResize = useCallback(
    (nativeEvent: MouseEvent, index: number) =>
      setContext((draftCtx) => {
        handleRowSizeHandleMouseDown(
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
      const { y, inHorizontalFreeze } = getGridPoint(
        context,
        refs.globalCache.freezen?.[context.currentSheetId],
        e,
        refs.cellArea.current!
      );
      const index = borderIndexAt(context.visibledatarow, y);
      if (e.button === 0 && index >= 0) {
        setBorder({ index, inFreeze: inHorizontalFreeze });
        startResize(nativeEvent, index);
        return;
      }
      setContext((draftCtx) => {
        handleRowHeaderMouseDown(
          draftCtx,
          refs.globalCache,
          nativeEvent,
          // hit-tested against the cells' rows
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
    if (context.luckysheet_rows_change_size) {
      return;
    }
    setHoverLocation({ row: -1, row_pre: -1, row_index: -1 });
    setBorder({ index: -1, inFreeze: false });
  }, [context.luckysheet_rows_change_size]);

  const onRowSizeHandleMouseDown = useCallback(
    (e: React.MouseEvent<HTMLDivElement, MouseEvent>) => {
      // the other buttons are for the header below
      if (e.button !== 0) return;
      startResize(e.nativeEvent, border.index);
      e.stopPropagation();
    },
    [border.index, startResize]
  );

  // double-click a row border: autofit (every selected row when the
  // border belongs to the selection)
  const onRowSizeHandleDoubleClick = useCallback(
    (e: React.MouseEvent<HTMLDivElement, MouseEvent>) => {
      e.stopPropagation();
      const { index } = border;
      if (index < 0) return;
      setContext((draftCtx) => {
        if (draftCtx.allowEdit === false) return;
        if (!checkProtection(draftCtx, "formatRows")) return;
        // on the double line of a hidden row: unhide it and fit it
        if (isHiddenAt(draftCtx.visibledatarow, index)) {
          const i = getSheetIndex(draftCtx, draftCtx.currentSheetId);
          // a filter shows its rows again, not the border
          if (
            i != null &&
            filterOwnedRows(draftCtx.luckysheetfile[i])[index] != null
          )
            return;
          delete draftCtx.config.rowhidden?.[index];
          if (i != null) draftCtx.luckysheetfile[i].config = draftCtx.config;
          autofitRows(draftCtx, [index]);
          return;
        }
        autofitRows(draftCtx, getAutofitTargets(draftCtx, "row", index));
      });
    },
    [border, setContext]
  );

  const onRowFreezeHandleMouseDown = useCallback(
    (e: React.MouseEvent<HTMLDivElement, MouseEvent>) => {
      const { nativeEvent } = e;
      setContext((draftCtx) => {
        handleRowFreezeHandleMouseDown(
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
          "rowHeader"
        );
      });
    },
    [refs.workbookContainer, setContext, settings, refs.cellArea]
  );

  useEffect(() => {
    const s = context.luckysheet_select_save || [];
    const selects: { row: number; row_pre: number; r1: number; r2: number }[] =
      [];
    joinSpans(s.map(({ row }) => row)).forEach(([r1, r2]) => {
      const row = rowLocationByIndex(r2, context.visibledatarow)[1];
      const row_pre = rowLocationByIndex(r1, context.visibledatarow)[0];
      if (_.isNumber(row_pre) && _.isNumber(row)) {
        selects.push({ row, row_pre, r1, r2 });
      }
    });
    setSelectedLocation(selects);
  }, [context.luckysheet_select_save, context.visibledatarow]);

  useEffect(() => {
    containerRef.current!.scrollTop = context.scrollTop;
  }, [context.scrollTop]);

  return (
    <div
      ref={containerRef}
      className="fortune-row-header"
      style={{
        width: context.rowHeaderWidth - 1,
        height: context.cellmainHeight,
      }}
      onMouseMove={onMouseMove}
      onMouseDown={onMouseDown}
      onMouseLeave={onMouseLeave}
      onContextMenu={onContextMenu}
    >
      <div
        className="fortune-rows-freeze-handle"
        onMouseDown={onRowFreezeHandleMouseDown}
        style={{
          top: freezeHandleTop || 0,
        }}
      />
      <div
        className="fortune-rows-change-size"
        ref={rowChangeSizeRef}
        onMouseDown={onRowSizeHandleMouseDown}
        onDoubleClick={onRowSizeHandleDoubleClick}
        style={{
          // straddles the border, 4px each side like the hover test (the
          // header's padding puts row 0 at 2px)
          top:
            (context.visibledatarow[border.index] ?? 0) -
            ROW_HANDLE_OFFSET +
            (border.inFreeze ? context.scrollTop : 0),
          height: HANDLE_SIZE,
          display:
            border.index >= 0 || context.luckysheet_rows_change_size
              ? "block"
              : "none",
          opacity: context.luckysheet_rows_change_size ? 1 : 0,
          // the double line of a hidden row (Excel's split cursor)
          cursor: isHiddenAt(context.visibledatarow, border.index)
            ? "row-resize"
            : undefined,
        }}
      />
      {!context.luckysheet_rows_change_size && hoverLocation.row_index >= 0 ? (
        <div
          className="fortune-row-header-hover"
          style={_.assign(
            {
              top: hoverLocation.row_pre,
              height: hoverLocation.row - hoverLocation.row_pre - 1,
              display: "block",
            },
            fixRowStyleOverflowInFreeze(
              context,
              hoverLocation.row_index,
              hoverLocation.row_index,
              refs.globalCache.freezen?.[context.currentSheetId]
            )
          )}
        />
      ) : null}
      {drawnSpans(
        context,
        refs.globalCache.freezen?.[context.currentSheetId],
        "row",
        selectedLocation,
        ({ r1, r2 }) => [r1, r2]
      ).map(({ row, row_pre, r1, r2 }, i) => (
        <div
          className="fortune-row-header-selected"
          key={i}
          style={_.assign(
            {
              top: row_pre,
              height: row - row_pre - 1,
              display: "block",
            },
            fixRowStyleOverflowInFreeze(
              context,
              r1,
              r2,
              refs.globalCache.freezen?.[context.currentSheetId]
            )
          )}
        />
      ))}
      {/* placeholder to overflow the container, making the container scrollable */}
      <div
        style={{ height: context.rh_height, width: 1 }}
        id="luckysheetrowHeader_0"
        className="luckysheetsheetchange"
      />
    </div>
  );
};

export default RowHeader;
