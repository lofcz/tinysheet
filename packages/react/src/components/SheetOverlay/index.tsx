import React, {
  useContext,
  useCallback,
  useRef,
  useEffect,
  useLayoutEffect,
  useMemo,
  useState,
} from "react";
import "./index.css";
import {
  getRangetxt,
  locale,
  drawArrow,
  handleCellAreaDoubleClick,
  handleCellAreaMouseDown,
  handleContextMenu,
  handleOverlayMouseMove,
  handleOverlayMouseUp,
  selectAll,
  israngeseleciton,
  boxInFrozenPanes,
  commitOpenEdit,
  handleOverlayTouchEnd,
  handleOverlayTouchMove,
  handleOverlayTouchStart,
  createDropCellRange,
  autoFillToDataEnd,
  getCellRowColumn,
  getCellHyperlink,
  showLinkCard,
  Context,
  GlobalCache,
  onCellsMoveStart,
  insertRowCol,
  getSheetIndex,
  fixRowStyleOverflowInFreeze,
  fixColumnStyleOverflowInFreeze,
  handleKeydownForZoom,
  handleReferenceBoxMouseDown,
  ReferenceDragHandle,
  getDragAutoScroll,
  frozenScrollMin,
  isCancelableGridDrag,
  cancelGridDrag,
  isComposingKey,
  api,
} from "@lofcz/tinysheet-core";
import _ from "lodash";
import WorkbookContext, { SetContextOptions } from "../../context";
import ColumnHeader from "./ColumnHeader";
import RowHeader from "./RowHeader";
import InputBox from "./InputBox";
import ScrollBar from "./ScrollBar";
import SearchReplace from "../SearchReplace";
import PasteSpecial from "../PasteSpecial";
import GoTo from "../GoTo";
import SplitPanes from "../SplitPanes";
import LinkEditCard from "../LinkEidtCard";
import FilterOptions from "../FilterOption";
import { useAlert } from "../../hooks/useAlert";
import ImgBoxs from "../ImgBoxs";
import NotationBoxes from "../NotationBoxes";
import { ChartDialogs, ChartEditor, ChartLayer } from "../Chart";
import RangeDialog from "../DataVerification/RangeDialog";
import { useDialog } from "../../hooks/useDialog";
import SVGIcon from "../SVGIcon";
import DropDownList from "../DataVerification/DropdownList";
import AutocompleteList from "./AutocompleteList";
import SpillRange from "./SpillRange";
import { TrackedScope } from "../../context/store";
import { getSheetOverlays } from "../../extensions";
import { activateOnKey } from "./activateOnKey";
import { frozenOffset } from "./frozenOffset";
import { drawnRanges } from "./spans";

// Children as constant elements, each rendered in its own TrackedScope: they
// re-render for the context fields they read, not with the overlay.
const COLUMN_HEADER = <ColumnHeader />;
const ROW_HEADER = <RowHeader />;
const SCROLLBAR_X = <ScrollBar axis="x" />;
const SCROLLBAR_Y = <ScrollBar axis="y" />;
const FILTER_OPTIONS = <FilterOptions />;
const INPUT_BOX = <InputBox />;
const AUTOCOMPLETE_LIST = <AutocompleteList />;
const NOTATION_BOXES = <NotationBoxes />;
const IMG_BOXES = <ImgBoxs />;
const CHART_LAYER = <ChartLayer />;
const SPLIT_PANES = <SplitPanes />;
const SPILL_RANGE = <SpillRange />;

const SheetOverlay: React.FC = () => {
  const { context, setContext, settings, refs } = useContext(WorkbookContext);
  // `selectionOnLoad: false`: no active-cell frame until the user clicks or types in the grid.
  const [showSelection, setShowSelection] = useState(
    settings.selectionOnLoad !== false
  );
  const { info, rightclick } = locale(context);
  const { showDialog } = useDialog();
  const containerRef = useRef<HTMLDivElement>(null);
  const bottomAddRowInputRef = useRef<HTMLInputElement>(null);
  const dataVerificationHintBoxRef = useRef<HTMLDivElement>(null);
  const [lastRangeText, setLastRangeText] = useState("");
  const [lastCellValue, setLastCellValue] = useState("");
  const { showAlert } = useAlert();
  // const isMobile = browser.mobilecheck();
  const cellAreaMouseDown = useCallback(
    (e: React.MouseEvent<HTMLDivElement, MouseEvent>) => {
      const { nativeEvent } = e;
      if (e.button !== 2) {
        // onContextMenu event will not call onMouseDown
        setContext((draftCtx) => {
          handleCellAreaMouseDown(
            draftCtx,
            refs.globalCache,
            nativeEvent,
            refs.cellInput.current!,
            refs.cellArea.current!,
            refs.fxInput.current!,
            refs.canvas.current!.getContext("2d")!
          );

          if (
            !_.isEmpty(draftCtx.luckysheet_select_save?.[0]) &&
            refs.cellInput.current &&
            // a formula edited in the formula bar keeps the focus there
            // while cells are clicked into it (Point mode)
            !(
              draftCtx.luckysheetCellUpdate.length > 0 &&
              document.activeElement === refs.fxInput.current
            )
          ) {
            setTimeout(() => {
              refs.cellInput.current?.focus({ preventScroll: true });
            });
          }
        });
      }
    },
    [
      setContext,
      refs.globalCache,
      refs.cellInput,
      refs.cellArea,
      refs.fxInput,
      refs.canvas,
    ]
  );

  const cellAreaContextMenu = useCallback(
    (e: React.MouseEvent<HTMLDivElement, MouseEvent>) => {
      const { nativeEvent } = e;
      setContext((draftCtx) => {
        handleContextMenu(
          draftCtx,
          settings,
          nativeEvent,
          refs.workbookContainer.current!,
          refs.cellArea.current!,
          "cell"
        );
      });
    },
    [refs.workbookContainer, setContext, settings, refs.cellArea]
  );

  const cellAreaDoubleClick = useCallback(
    (e: React.MouseEvent<HTMLDivElement, MouseEvent>) => {
      const { nativeEvent } = e;
      setContext((draftCtx) => {
        handleCellAreaDoubleClick(
          draftCtx,
          refs.globalCache,
          settings,
          nativeEvent,
          refs.cellArea.current!
        );
      });
    },
    [refs.cellArea, refs.globalCache, setContext, settings]
  );

  // dragging the border of a formula reference's box moves the reference, a
  // corner resizes it; the editor keeps the focus
  const referenceBoxMouseDown = useCallback(
    (
      e: React.MouseEvent<HTMLDivElement>,
      rangeIndex: number,
      handle: ReferenceDragHandle
    ) => {
      if (e.button !== 0) return;
      e.preventDefault();
      e.stopPropagation();
      const { nativeEvent } = e;
      setContext((draftCtx) => {
        handleReferenceBoxMouseDown(
          draftCtx,
          refs.globalCache,
          nativeEvent,
          refs.cellInput.current!,
          refs.fxInput.current,
          containerRef.current!,
          rangeIndex,
          handle
        );
      });
    },
    [refs.cellInput, refs.fxInput, refs.globalCache, setContext]
  );

  // The cell area's DOM scroll mirrors the sheet's scroll (its overlays are
  // placed in sheet coordinates). The browser may scroll it on its own, e.g.
  // to bring the focused cell editor into view: that would move every
  // overlay (selection, editor...) off the cells drawn on the canvas.
  const onCellAreaScroll = useCallback(
    (e: React.UIEvent<HTMLDivElement>) => {
      const el = e.currentTarget;
      if (el.scrollTop !== context.scrollTop) el.scrollTop = context.scrollTop;
      if (el.scrollLeft !== context.scrollLeft) {
        el.scrollLeft = context.scrollLeft;
      }
    },
    [context]
  );

  const onLeftTopClick = useCallback(() => {
    setContext((draftCtx) => {
      if (israngeseleciton(draftCtx)) return;
      commitOpenEdit(draftCtx);
      selectAll(draftCtx);
    });
    // keyboard (typing, Delete, Ctrl+V) goes on to the grid, as after a
    // click on a cell
    refs.cellInput.current?.focus({ preventScroll: true });
  }, [refs.cellInput, setContext]);

  const debouncedShowLinkCard = useMemo(
    () =>
      _.debounce(
        (
          globalCache: GlobalCache,
          r: number,
          c: number,
          isEditing: boolean,
          sheetId: string,
          skip = false
        ) => {
          if (skip || globalCache.linkCard?.mouseEnter) return;
          setContext((draftCtx) => {
            if (draftCtx.currentSheetId === sheetId)
              showLinkCard(draftCtx, r, c, isEditing);
          });
        },
        800
      ),
    [setContext]
  );
  useEffect(
    () => () => debouncedShowLinkCard.cancel(),
    [debouncedShowLinkCard]
  );

  const overShowLinkCard = useCallback(
    (
      ctx: Context,
      globalCache: GlobalCache,
      e: MouseEvent,
      container: HTMLDivElement,
      scrollX: HTMLDivElement,
      scrollY: HTMLDivElement
    ) => {
      const rc = getCellRowColumn(ctx, e, container, scrollX, scrollY);
      if (rc == null) return;
      const id = ctx.currentSheetId;
      // the pointer may be on the ribbon or a dialog over the cell
      const link = refs.cellArea.current?.contains(e.target as Node)
        ? getCellHyperlink(ctx, rc.r, rc.c)
        : undefined;
      if (link == null) {
        debouncedShowLinkCard(globalCache, rc.r, rc.c, false, id);
      } else {
        showLinkCard(ctx, rc.r, rc.c, false);
        debouncedShowLinkCard(globalCache, rc.r, rc.c, false, id, true);
      }
    },
    [debouncedShowLinkCard, refs.cellArea]
  );

  // Auto-scroll: while a drag (selecting, filling, moving cells) holds the
  // pointer past the grid's edge, the sheet keeps scrolling, one step per
  // frame even when the pointer stays still, and the drag follows.
  const autoScroll = useRef<{
    frame: number | null;
    time: number;
    event: MouseEvent | null;
  }>({ frame: null, time: 0, event: null });
  const autoScrollStep = useRef<() => void>(() => {});
  autoScrollStep.current = () => {
    const state = autoScroll.current;
    state.frame = null;
    const e = state.event;
    const container = containerRef.current;
    const barX = refs.scrollbarX.current;
    const barY = refs.scrollbarY.current;
    if (!e || !container || !barX || !barY) return;
    const now = performance.now();
    const dt = state.time ? now - state.time : 16;
    const { dx, dy } = getDragAutoScroll(
      context,
      refs.globalCache,
      e,
      container,
      dt
    );
    if (!dx && !dy) {
      state.time = 0;
      return;
    }
    state.time = now;
    // at least a pixel per frame, whatever the frame rate
    const px = (d: number) =>
      d === 0 ? 0 : Math.sign(d) * Math.max(1, Math.round(Math.abs(d)));
    const min = frozenScrollMin(context);
    if (dx) barX.scrollLeft = Math.max(min.left, barX.scrollLeft + px(dx));
    if (dy) barY.scrollTop = Math.max(min.top, barY.scrollTop + px(dy));
    // the browser clamps them to the scroll range
    const left = barX.scrollLeft;
    const top = barY.scrollTop;
    if (left !== context.scrollLeft || top !== context.scrollTop) {
      setContext((draftCtx) => {
        draftCtx.scrollLeft = left;
        draftCtx.scrollTop = top;
        // extend the drag to what scrolled into view
        handleOverlayMouseMove(
          draftCtx,
          refs.globalCache,
          e,
          refs.cellInput.current!,
          barX,
          barY,
          container,
          refs.fxInput.current
        );
      });
    }
    state.frame = requestAnimationFrame(() => autoScrollStep.current());
  };
  useEffect(
    () => () => {
      const { frame } = autoScroll.current;
      if (frame != null) cancelAnimationFrame(frame);
    },
    []
  );

  const onMouseMove = useCallback(
    (nativeEvent: MouseEvent) => {
      // a drag with the primary button: auto-scroll past the grid's edge
      // eslint-disable-next-line no-bitwise
      if (nativeEvent.buttons & 1) {
        const state = autoScroll.current;
        state.event = nativeEvent;
        if (state.frame == null) {
          state.frame = requestAnimationFrame(() => autoScrollStep.current());
        }
      }
      setContext((draftCtx) => {
        overShowLinkCard(
          draftCtx,
          refs.globalCache,
          nativeEvent,
          containerRef.current!,
          refs.scrollbarX.current!,
          refs.scrollbarY.current!
        );
        handleOverlayMouseMove(
          draftCtx,
          refs.globalCache,
          nativeEvent,
          refs.cellInput.current!,
          refs.scrollbarX.current!,
          refs.scrollbarY.current!,
          containerRef.current!,
          refs.fxInput.current
        );
      });
    },
    [
      overShowLinkCard,
      refs.cellInput,
      refs.fxInput,
      refs.globalCache,
      refs.scrollbarX,
      refs.scrollbarY,
      setContext,
    ]
  );

  const onMouseUp = useCallback(
    (nativeEvent: MouseEvent) => {
      const scrolling = autoScroll.current;
      if (scrolling.frame != null) cancelAnimationFrame(scrolling.frame);
      scrolling.frame = null;
      scrolling.time = 0;
      scrolling.event = null;
      setContext((draftCtx) => {
        try {
          handleOverlayMouseUp(
            draftCtx,
            refs.globalCache,
            settings,
            nativeEvent,
            refs.scrollbarX.current!,
            refs.scrollbarY.current!,
            containerRef.current!,
            refs.cellInput.current,
            refs.fxInput.current
          );
        } catch (e: any) {
          showAlert(e.message);
        }
      });
    },
    [
      refs.cellInput,
      refs.fxInput,
      refs.globalCache,
      refs.scrollbarX,
      refs.scrollbarY,
      setContext,
      settings,
      showAlert,
    ]
  );

  const onKeyDownForZoom = useCallback(
    (ev: KeyboardEvent) => {
      // the shortcut of the page (or of another workbook on it) otherwise
      if (!refs.workbookContainer.current?.contains(ev.target as Node)) return;
      const newZoom = handleKeydownForZoom(ev, context.zoomRatio);
      if (newZoom !== context.zoomRatio) {
        setContext(
          (ctx) => {
            ctx.zoomRatio = newZoom;
            ctx.luckysheetfile[
              getSheetIndex(ctx, ctx.currentSheetId)!
            ].zoomRatio = newZoom;
          },
          { noHistory: true }
        );
      }
    },
    [context.zoomRatio, refs.workbookContainer, setContext]
  );

  const onTouchStart = useCallback(
    (e: React.TouchEvent<HTMLDivElement>) => {
      const { nativeEvent } = e;
      setContext((draftContext) => {
        handleOverlayTouchStart(draftContext, nativeEvent, refs.globalCache);
      });
      e.stopPropagation();
    },
    [refs.globalCache, setContext]
  );

  const onTouchMove = useCallback(
    (e: React.TouchEvent<HTMLDivElement>) => {
      const { nativeEvent } = e;
      setContext((draftCtx) => {
        handleOverlayTouchMove(
          draftCtx,
          nativeEvent,
          refs.globalCache,
          refs.scrollbarX.current!,
          refs.scrollbarY.current!
        );
      });
      // e.stopPropagation();
    },
    [refs.globalCache, refs.scrollbarX, refs.scrollbarY, setContext]
  );

  const onTouchEnd = useCallback(() => {
    handleOverlayTouchEnd(refs.globalCache);
  }, [refs.globalCache]);

  const backToTop = () =>
    setContext((ctx) => {
      ctx.scrollTop = 0;
    });
  const handleBottomAddRow = useCallback(() => {
    const valueStr =
      bottomAddRowInputRef.current?.value || context.addDefaultRows.toString();
    const value = parseInt(valueStr, 10);
    if (Number.isNaN(value)) {
      return;
    }
    if (value < 1) {
      return;
    }
    const insertRowColOp: SetContextOptions["insertRowColOp"] = {
      type: "row",
      index:
        context.luckysheetfile[
          getSheetIndex(context, context!.currentSheetId! as string) as number
        ].data!.length - 1,
      count: value,
      direction: "rightbottom",
      id: context.currentSheetId,
    };
    setContext(
      (draftCtx) => {
        try {
          insertRowCol(draftCtx, insertRowColOp, false);
        } catch (err: any) {
          if (err.message === "maxExceeded") showAlert(rightclick.rowOverLimit);
        }
      },
      { insertRowColOp }
    );
  }, [context, rightclick.rowOverLimit, setContext, showAlert]);

  useEffect(() => {
    setContext((draftCtx) => {
      const sheetIndex = getSheetIndex(draftCtx, draftCtx.currentSheetId);
      if (sheetIndex === undefined || sheetIndex === null) return;

      const currentSheet = draftCtx.luckysheetfile[sheetIndex];

      // Only reset selection if there's no existing selection
      if (!currentSheet.luckysheet_select_save?.length) {
        api.setSelection(draftCtx, [{ row: [0, 0], column: [0, 0] }], {});
      }
    });
  }, [context.currentSheetId, setContext]);

  useEffect(() => {
    const { warnDialog } = context;
    if (warnDialog) {
      // taken: the same warning is shown again the next time
      setContext(
        (ctx) => {
          ctx.warnDialog = undefined;
        },
        { noHistory: true }
      );
      setTimeout(() => {
        showDialog(warnDialog, "ok");
      }, 240);
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [context.warnDialog]);

  useEffect(() => {
    refs.cellArea.current!.scrollLeft = context.scrollLeft;
    refs.cellArea.current!.scrollTop = context.scrollTop;
  }, [
    context.scrollLeft,
    context.scrollTop,
    refs.cellArea,
    refs.cellArea.current?.scrollLeft,
    refs.cellArea.current?.scrollTop,
  ]);

  // useEffect(() => {
  //   // ensure cell input is always focused to accept first key stroke on cell
  //   if (!context.editingCommentBox) {
  //     refs.cellInput.current?.focus({ preventScroll: true });
  //   }
  // }, [
  //   context.editingCommentBox,
  //   context.luckysheet_select_save,
  //   refs.cellInput,
  // ]);

  useLayoutEffect(() => {
    if (
      context.commentBoxes ||
      context.hoveredCommentBox ||
      context.editingCommentBox
    ) {
      _.concat(
        context.commentBoxes?.filter(
          (v) => v.rc !== context.editingCommentBox?.rc
        ),
        [context.hoveredCommentBox, context.editingCommentBox]
      ).forEach((box) => {
        if (box) {
          drawArrow(box.rc, box.size);
        }
      });
    }
  }, [
    context.commentBoxes,
    context.hoveredCommentBox,
    context.editingCommentBox,
  ]);

  useEffect(() => {
    document.addEventListener("mousemove", onMouseMove);
    return () => {
      document.removeEventListener("mousemove", onMouseMove);
    };
  }, [onMouseMove]);

  useEffect(() => {
    document.addEventListener("mouseup", onMouseUp);
    return () => {
      document.removeEventListener("mouseup", onMouseUp);
    };
  }, [onMouseUp]);

  // Esc while dragging the selection's border, the fill handle, a header
  // border, a freeze line or a picture cancels the drag (Excel)
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (
        e.key !== "Escape" ||
        !isCancelableGridDrag(context, refs.globalCache)
      ) {
        return;
      }
      e.preventDefault();
      e.stopPropagation();
      const scrolling = autoScroll.current;
      if (scrolling.frame != null) cancelAnimationFrame(scrolling.frame);
      scrolling.frame = null;
      scrolling.event = null;
      setContext((draftCtx) => {
        cancelGridDrag(draftCtx, refs.globalCache, containerRef.current!);
      });
    };
    document.addEventListener("keydown", onKeyDown, true);
    return () => document.removeEventListener("keydown", onKeyDown, true);
  }, [context, refs.globalCache, setContext]);

  useEffect(() => {
    document.addEventListener("keydown", onKeyDownForZoom);
    return () => {
      document.removeEventListener("keydown", onKeyDownForZoom);
    };
  }, [onKeyDownForZoom]);

  const rangeText = useMemo(() => {
    const lastSelection = _.last(context.luckysheet_select_save);
    if (
      !(
        lastSelection &&
        lastSelection.row_focus != null &&
        lastSelection.column_focus != null
      )
    )
      return "";
    const rf = lastSelection.row_focus;
    const cf = lastSelection.column_focus;
    if (context.config.merge != null && `${rf}_${cf}` in context.config.merge) {
      return getRangetxt(context, context.currentSheetId, {
        column: [cf, cf],
        row: [rf, rf],
      });
    }

    const rawRangeTxt = getRangetxt(
      context,
      context.currentSheetId,
      lastSelection
    );
    // Return with formatting for better screen reading
    // Format single-cell selections (e.g., "AA12" → "AA. 12")
    // Format range selections (e.g., "A1:BB100" → "A. 1: BB. 100")
    return rawRangeTxt.replace(/([A-Z]+)(\d+)/g, "$1. $2");
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [context.currentSheetId, context.luckysheet_select_save]);

  const cellValue = () => {
    if ((context.luckysheet_select_save?.length ?? 0) > 0) {
      const selection =
        context.luckysheet_select_save?.[
          context.luckysheet_select_save.length - 1
        ];
      if (!selection) return "";
      const sheetIndex = getSheetIndex(context, context.currentSheetId);
      if (sheetIndex === undefined || sheetIndex === null) return "";
      const rowFocus = selection.row_focus ?? 0;
      const columnFocus = selection.column_focus ?? 0;
      const cellVal =
        context.luckysheetfile[sheetIndex]?.data?.[rowFocus]?.[columnFocus]
          ?.m || "";
      return cellVal;
    }
    return "";
  };

  const computedCellValue = cellValue();

  // Selection look (Excel): several ranges show as fills only, the active
  // cell stays clear of the fill, Select All lights up when all is selected.
  const selections = context.luckysheet_select_save ?? [];
  const multiSelection = selections.length > 1;
  const freezeCache = refs.globalCache.freezen?.[context.currentSheetId];
  const lastSel = _.last(selections);
  const focusStyle: React.CSSProperties = lastSel
    ? _.assign(
        {
          left: lastSel.left,
          top: lastSel.top,
          width: lastSel.width || 0,
          height: lastSel.height || 0,
          display: "block",
        },
        fixRowStyleOverflowInFreeze(
          context,
          lastSel.row_focus || 0,
          lastSel.row_focus || 0,
          freezeCache
        ),
        fixColumnStyleOverflowInFreeze(
          context,
          lastSel.column_focus || 0,
          lastSel.column_focus || 0,
          freezeCache
        )
      )
    : {};
  // core places the arrow and the message of a list cell in the sheet; in the
  // frozen panes they stay with the cell
  const activeCellOffset = frozenOffset(
    context,
    freezeCache,
    lastSel?.row_focus ?? 0,
    lastSel?.column_focus ?? 0
  );
  const listCellOffset = {
    marginTop: activeCellOffset.top,
    marginLeft: activeCellOffset.left,
  };
  const selectionBoxStyle = (selection: (typeof selections)[number]) =>
    _.assign(
      {
        left: selection.left_move,
        top: selection.top_move,
        width: selection?.width_move || 0,
        height: selection?.height_move || 0,
        display: "block",
      },
      fixRowStyleOverflowInFreeze(
        context,
        selection.row[0],
        selection.row[1],
        freezeCache
      ),
      fixColumnStyleOverflowInFreeze(
        context,
        selection.column[0],
        selection.column[1],
        freezeCache
      )
    ) as React.CSSProperties & {
      left: number;
      top: number;
      width: number;
      height: number;
    };
  // The fill of the range holding the active cell has a hole there.
  const selectionFillStyle = (
    selection: (typeof selections)[number],
    holdsFocus: boolean
  ): React.CSSProperties | undefined => {
    if (!holdsFocus || focusStyle.display === "none") return undefined;
    const box = selectionBoxStyle(selection);
    const x = Number(focusStyle.left) - box.left;
    const y = Number(focusStyle.top) - box.top;
    const w = Number(focusStyle.width);
    const h = Number(focusStyle.height);
    if (![x, y, w, h].every(Number.isFinite)) return undefined;
    // the active cell is the whole range: nothing to fill
    if (x <= 0 && y <= 0 && x + w >= box.width && y + h >= box.height) {
      return { display: "none" };
    }
    return {
      clipPath: `polygon(evenodd, 0 0, 100% 0, 100% 100%, 0 100%, 0 0, ${x}px ${y}px, ${
        x + w
      }px ${y}px, ${x + w}px ${y + h}px, ${x}px ${y + h}px, ${x}px ${y}px)`,
    };
  };
  const allSelected =
    selections.length === 1 &&
    selections[0].row[0] <= 0 &&
    selections[0].column[0] <= 0 &&
    selections[0].row[1] >= context.visibledatarow.length - 1 &&
    selections[0].column[1] >= context.visibledatacolumn.length - 1;

  useEffect(() => {
    if (context.sheetFocused) {
      setLastRangeText(String(rangeText));
      setLastCellValue(String(cellValue()));
    }
  }, [context.sheetFocused]); // Runs only when sheet focus toggles

  return (
    <main
      className="fortune-sheet-overlay"
      ref={containerRef}
      onKeyDownCapture={() => {
        if (!showSelection) setShowSelection(true);
      }}
      onTouchStart={onTouchStart}
      onTouchMove={onTouchMove}
      onTouchEnd={onTouchEnd}
      tabIndex={-1}
      style={{
        width: context.luckysheetTableContentHW[0],
        height: context.luckysheetTableContentHW[1],
      }}
    >
      <div className="fortune-col-header-wrap">
        <div
          className="fortune-left-top"
          onClick={onLeftTopClick}
          onKeyDown={activateOnKey(onLeftTopClick)}
          tabIndex={0}
          data-all-selected={allSelected || undefined}
          style={{
            width: context.rowHeaderWidth - 2,
            height: context.columnHeaderHeight - 2,
          }}
        />
        <TrackedScope>{COLUMN_HEADER}</TrackedScope>
      </div>
      {(context.showSearch || context.showReplace) && (
        <SearchReplace getContainer={() => containerRef.current!} />
      )}
      {context.showPasteSpecial && <PasteSpecial />}
      {context.showGoTo && <GoTo />}
      <TrackedScope>{SPLIT_PANES}</TrackedScope>
      <div className="fortune-row-body">
        <TrackedScope>{ROW_HEADER}</TrackedScope>
        <TrackedScope>{SCROLLBAR_X}</TrackedScope>
        <TrackedScope>{SCROLLBAR_Y}</TrackedScope>
        <div
          ref={refs.cellArea}
          className="fortune-cell-area"
          onMouseDown={(e) => {
            if (!showSelection) setShowSelection(true);
            cellAreaMouseDown(e);
          }}
          onDoubleClick={cellAreaDoubleClick}
          onContextMenu={cellAreaContextMenu}
          onScroll={onCellAreaScroll}
          style={{
            width: context.cellmainWidth,
            height: context.cellmainHeight,
            // Excel: the thick cross over cells, the thin one while
            // filling, the move arrows while moving the selection
            cursor: context.luckysheet_cell_selected_extend
              ? "crosshair"
              : context.luckysheet_cell_selected_move
                ? "move"
                : "cell",
          }}
        >
          <div id="fortune-formula-functionrange" />
          {context.formulaRangeSelect && (
            <div
              className="fortune-selection-copy fortune-formula-functionrange-select"
              style={boxInFrozenPanes(
                context,
                freezeCache,
                context.formulaRangeSelect
              )}
            >
              <div className="fortune-selection-copy-top fortune-copy" />
              <div className="fortune-selection-copy-right fortune-copy" />
              <div className="fortune-selection-copy-bottom fortune-copy" />
              <div className="fortune-selection-copy-left fortune-copy" />
              <div className="fortune-selection-copy-hc" />
            </div>
          )}
          {context.formulaRangeHighlight.map((v) => {
            const { rangeIndex, backgroundColor } = v;
            return (
              <div
                key={rangeIndex}
                id="fortune-formula-functionrange-highlight"
                className="fortune-selection-highlight fortune-formula-functionrange-highlight"
                style={boxInFrozenPanes(context, freezeCache, v)}
              >
                {["top", "right", "bottom", "left"].map((d) => (
                  <div
                    key={d}
                    data-type={d}
                    className={`fortune-selection-copy-${d} fortune-copy`}
                    style={{ backgroundColor }}
                    onMouseDown={(e) =>
                      referenceBoxMouseDown(e, rangeIndex, "move")
                    }
                  />
                ))}
                <div
                  className="fortune-selection-copy-hc"
                  style={{ backgroundColor }}
                />
                {(["lt", "rt", "lb", "rb"] as const).map((d) => (
                  <div
                    key={d}
                    data-type={d}
                    className={`fortune-selection-highlight-${d} luckysheet-highlight`}
                    style={{ backgroundColor }}
                    onMouseDown={(e) => referenceBoxMouseDown(e, rangeIndex, d)}
                  />
                ))}
              </div>
            );
          })}
          <div
            className="luckysheet-row-count-show luckysheet-count-show"
            id="luckysheet-row-count-show"
          />
          <div
            className="luckysheet-column-count-show luckysheet-count-show"
            id="luckysheet-column-count-show"
          />
          <div
            className="fortune-change-size-line"
            hidden={
              !context.luckysheet_cols_change_size &&
              !context.luckysheet_rows_change_size &&
              !context.luckysheet_cols_freeze_drag &&
              !context.luckysheet_rows_freeze_drag
            }
          />
          <div
            className="fortune-freeze-drag-line"
            hidden={
              !context.luckysheet_cols_freeze_drag &&
              !context.luckysheet_rows_freeze_drag
            }
          />
          <div
            className="luckysheet-cell-selected-focus"
            data-multi={multiSelection || undefined}
            style={
              showSelection ? focusStyle : { ...focusStyle, display: "none" }
            }
            onMouseDown={(e) => e.preventDefault()}
          />
          <TrackedScope>{SPILL_RANGE}</TrackedScope>
          {getSheetOverlays().map(({ key, Component }) => (
            <TrackedScope key={key}>
              <Component />
            </TrackedScope>
          ))}
          {(context.luckysheet_selection_range?.length ?? 0) > 0 && (
            <div id="fortune-selection-copy">
              {context.luckysheet_selection_range!.map((range) => {
                const r1 = range.row[0];
                const r2 = range.row[1];
                const c1 = range.column[0];
                const c2 = range.column[1];

                const row = context.visibledatarow[r2];
                const row_pre =
                  r1 - 1 === -1 ? 0 : context.visibledatarow[r1 - 1];
                const col = context.visibledatacolumn[c2];
                const col_pre =
                  c1 - 1 === -1 ? 0 : context.visibledatacolumn[c1 - 1];
                // lines just inserted get their sizes a moment later
                if (row === undefined || col === undefined) return null;

                return (
                  <div
                    className="fortune-selection-copy"
                    key={`${r1}-${r2}-${c1}-${c2}`}
                    style={{
                      left: col_pre,
                      width: col - col_pre - 1,
                      top: row_pre,
                      height: row - row_pre - 1,
                      ...fixRowStyleOverflowInFreeze(
                        context,
                        r1,
                        r2,
                        freezeCache
                      ),
                      ...fixColumnStyleOverflowInFreeze(
                        context,
                        c1,
                        c2,
                        freezeCache
                      ),
                    }}
                  >
                    <div className="fortune-selection-copy-top fortune-copy" />
                    <div className="fortune-selection-copy-right fortune-copy" />
                    <div className="fortune-selection-copy-bottom fortune-copy" />
                    <div className="fortune-selection-copy-left fortune-copy" />
                    <div className="fortune-selection-copy-hc" />
                  </div>
                );
              })}
            </div>
          )}
          <div id="luckysheet-chart-rangeShow" />
          <div className="fortune-cell-selected-extend" />
          <div
            className="fortune-cell-selected-move"
            id="fortune-cell-selected-move"
            onMouseDown={(e) => e.preventDefault()}
          />
          {(context.luckysheet_select_save?.length ?? 0) > 0 && (
            <div id="luckysheet-cell-selected-boxs" hidden={!showSelection}>
              {drawnRanges(
                context,
                freezeCache,
                context.luckysheet_select_save!
              ).map(({ range: selection, index }) => (
                <div
                  key={index}
                  id="luckysheet-cell-selected"
                  className="luckysheet-cell-selected"
                  data-multi={multiSelection || undefined}
                  data-editing={
                    context.luckysheetCellUpdate.length > 0 || undefined
                  }
                  style={selectionBoxStyle(selection)}
                  onMouseDown={(e) => {
                    e.stopPropagation();
                    if (e.button !== 0) return;
                    const { nativeEvent } = e;
                    setContext((draftCtx) => {
                      onCellsMoveStart(
                        draftCtx,
                        refs.globalCache,
                        nativeEvent,
                        refs.scrollbarX.current!,
                        refs.scrollbarY.current!,
                        containerRef.current!
                      );
                    });
                  }}
                >
                  <div
                    className="luckysheet-cs-fill"
                    style={selectionFillStyle(
                      selection,
                      index === selections.length - 1
                    )}
                  />
                  <div className="luckysheet-cs-inner-border" />
                  <div
                    className="luckysheet-cs-fillhandle"
                    onMouseDown={(e) => {
                      const { nativeEvent } = e;
                      setContext((draftContext) => {
                        createDropCellRange(
                          draftContext,
                          nativeEvent,
                          containerRef.current!,
                          refs.globalCache.freezen?.[
                            draftContext.currentSheetId
                          ]
                        );
                      });
                      e.stopPropagation();
                    }}
                    onDoubleClick={(e) => {
                      // fill down to the end of the adjacent data
                      e.stopPropagation();
                      setContext((draftContext) => {
                        autoFillToDataEnd(draftContext);
                      });
                    }}
                  />
                  <div className="luckysheet-cs-inner-border" />
                  <div
                    className="luckysheet-cs-draghandle-top luckysheet-cs-draghandle"
                    onMouseDown={(e) => e.preventDefault()}
                  />
                  <div
                    className="luckysheet-cs-draghandle-bottom luckysheet-cs-draghandle"
                    onMouseDown={(e) => e.preventDefault()}
                  />
                  <div
                    className="luckysheet-cs-draghandle-left luckysheet-cs-draghandle"
                    onMouseDown={(e) => e.preventDefault()}
                  />
                  <div
                    className="luckysheet-cs-draghandle-right luckysheet-cs-draghandle"
                    onMouseDown={(e) => e.preventDefault()}
                  />
                  <div className="luckysheet-cs-touchhandle luckysheet-cs-touchhandle-lt">
                    <div className="luckysheet-cs-touchhandle-btn" />
                  </div>
                  <div className="luckysheet-cs-touchhandle luckysheet-cs-touchhandle-rb">
                    <div className="luckysheet-cs-touchhandle-btn" />
                  </div>
                </div>
              ))}
            </div>
          )}
          {(context.presences?.length ?? 0) > 0 &&
            context.presences!.map((presence, index) => {
              if (presence.sheetId !== context.currentSheetId) {
                return null;
              }
              const {
                selection: { r, c },
                color,
              } = presence;
              const row_pre = r - 1 === -1 ? 0 : context.visibledatarow[r - 1];
              const col_pre =
                c - 1 === -1 ? 0 : context.visibledatacolumn[c - 1];
              const row = context.visibledatarow[r];
              const col = context.visibledatacolumn[c];
              const width = col - col_pre - 1;
              const height = row - row_pre - 1;
              const usernameStyle = {
                maxWidth: width + 1,
                backgroundColor: color,
              };
              _.set(usernameStyle, r === 0 ? "top" : "bottom", height);
              const frozenRow = fixRowStyleOverflowInFreeze(
                context,
                r,
                r,
                freezeCache
              );

              return (
                <div
                  key={presence?.userId || index}
                  className="fortune-presence-selection"
                  style={{
                    left: col_pre,
                    width,
                    height,
                    ...frozenRow,
                    ...fixColumnStyleOverflowInFreeze(
                      context,
                      c,
                      c,
                      freezeCache
                    ),
                    top: (frozenRow.top ?? row_pre) - 2,
                    borderColor: color,
                    borderWidth: 1,
                  }}
                >
                  <div
                    className="fortune-presence-username"
                    style={usernameStyle}
                  >
                    {presence.username}
                  </div>
                </div>
              );
            })}
          {context.linkCard?.sheetId === context.currentSheetId && (
            <LinkEditCard key={context.linkCard.rc} {...context.linkCard} />
          )}
          {context.rangeDialog?.show && <RangeDialog />}
          <TrackedScope>{FILTER_OPTIONS}</TrackedScope>
          <TrackedScope>{INPUT_BOX}</TrackedScope>
          <TrackedScope>{AUTOCOMPLETE_LIST}</TrackedScope>
          <TrackedScope>{NOTATION_BOXES}</TrackedScope>
          <div id="luckysheet-multipleRange-show" />
          <div id="luckysheet-dynamicArray-hightShow" />
          <TrackedScope>{IMG_BOXES}</TrackedScope>
          <TrackedScope>{CHART_LAYER}</TrackedScope>
          <div
            id="luckysheet-dataVerification-dropdown-btn"
            onClick={() => {
              setContext((ctx) => {
                ctx.dataVerificationDropDownList = true;
                dataVerificationHintBoxRef.current!.style.display = "none";
              });
            }}
            tabIndex={0}
            style={{ display: "none", ...listCellOffset }}
          >
            <SVGIcon name="combo-arrow" width={16} />
          </div>
          {context.dataVerificationDropDownList && <DropDownList />}
          {/* <div
            id="luckysheet-dataVerification-dropdown-List"
            className="luckysheet-mousedown-cancel"
          /> */}
          <div
            id="luckysheet-dataVerification-showHintBox"
            className="luckysheet-mousedown-cancel"
            ref={dataVerificationHintBoxRef}
            style={listCellOffset}
          />
          <div className="luckysheet-cell-copy" />
          <div className="luckysheet-grdblkflowpush" />
          <div
            id="luckysheet-cell-flow_0"
            className="luckysheet-cell-flow luckysheetsheetchange"
          >
            <div className="luckysheet-cell-flow-clip">
              <div className="luckysheet-grdblkpush" />
              <div
                id="luckysheetcoltable_0"
                className="luckysheet-cell-flow-col"
              >
                <div
                  id="luckysheet-sheettable_0"
                  className="luckysheet-cell-sheettable"
                  style={{
                    height: context.rh_height,
                    width: context.ch_width,
                  }}
                />
                <div
                  id="luckysheet-bottom-controll-row"
                  className="luckysheet-bottom-controll-row"
                  onMouseDown={(e) => e.stopPropagation()}
                  onMouseUp={(e) => e.stopPropagation()}
                  // onMouseMove={(e) => {
                  //   e.stopPropagation();
                  //   e.preventDefault();
                  // }}
                  onKeyDown={(e) => e.stopPropagation()}
                  onKeyUp={(e) => e.stopPropagation()}
                  onKeyPress={(e) => e.stopPropagation()}
                  onClick={(e) => e.stopPropagation()}
                  onDoubleClick={(e) => e.stopPropagation()}
                  tabIndex={0}
                  style={{
                    left: context.scrollLeft,
                    display:
                      context.allowEdit && settings.showAddRows !== false
                        ? "block"
                        : "none",
                  }}
                >
                  <div
                    className="fortune-add-row-button"
                    onClick={handleBottomAddRow}
                    onKeyDown={activateOnKey(handleBottomAddRow)}
                    tabIndex={0}
                  >
                    {info.add}
                  </div>
                  <input
                    ref={bottomAddRowInputRef}
                    type="text"
                    style={{ width: 50 }}
                    placeholder={context.addDefaultRows.toString()}
                    onKeyDown={(e) => {
                      if (e.key === "Enter" && !isComposingKey(e.nativeEvent)) {
                        handleBottomAddRow();
                      }
                    }}
                  />{" "}
                  <span style={{ fontSize: 14 }}>{info.row}</span>{" "}
                  <span style={{ fontSize: 14, color: "#9c9c9c" }}>
                    ({info.addLast})
                  </span>
                  <span
                    className="fortune-add-row-button"
                    onClick={backToTop}
                    onKeyDown={activateOnKey(backToTop)}
                    tabIndex={0}
                  >
                    {info.backTop}
                  </span>
                </div>
              </div>
            </div>
          </div>
        </div>
      </div>
      <ChartEditor />
      <ChartDialogs />
      <div id="sr-selection" className="sr-only" role="alert">
        {!rangeText.includes("NaN")
          ? `${rangeText} ${computedCellValue}`
          : `A1. ${info.sheetSrIntro}`}
      </div>
      <div id="sr-sheetFocus" className="sr-only" role="alert">
        {context.sheetFocused
          ? `${lastRangeText} ${lastCellValue ? `${lastCellValue}.` : ""} ${
              info.sheetIsFocused
            }`
          : `Toolbar. ${info.sheetNotFocused}`}
      </div>
    </main>
  );
};

export default SheetOverlay;
