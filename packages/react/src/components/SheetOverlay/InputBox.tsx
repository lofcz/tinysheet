import {
  activeCellRange,
  cancelNormalSelected,
  checkProtection,
  getCellEditText,
  getCellValue,
  getInlineStringHTML,
  getStyleByCell,
  isInlineStringCell,
  moveToEnd,
  getFlowdata,
  handleFormulaInput,
  scrollToActiveCell,
  setEditMode,
  createRangeHightlight,
  isShowHidenCR,
  escapeHtml,
  isAllowEdit,
  isCellContentHidden,
  isComposingKey,
  getEditingSheetId,
  getEditorArrowAction,
  returnToEditSheet,
  fixRowStyleOverflowInFreeze,
  fixColumnStyleOverflowInFreeze,
  cellFontName,
  defaultFontFamily,
  resolveCellFill,
  resolveCellTextColor,
} from "@lofcz/tinysheet-core";
import React, {
  useContext,
  useEffect,
  useMemo,
  useRef,
  useCallback,
  useLayoutEffect,
  useState,
} from "react";
import _ from "lodash";
import WorkbookContext from "../../context";
import ContentEditable from "./ContentEditable";
import FormulaSearch from "./FormulaSearch";
import FormulaHint from "./FormulaHint";
import usePrevious from "../../hooks/usePrevious";
import {
  insertEditorLineBreak,
  useFormulaEditorKeys,
} from "./FormulaSearch/useFormulaEditorKeys";

const InputBox: React.FC = () => {
  const { context, setContext, refs } = useContext(WorkbookContext);
  const inputRef = useRef<HTMLDivElement>(null);
  const lastKeyDownEventRef = useRef<KeyboardEvent | null>(null);
  const prevCellUpdate = usePrevious<any[]>(context.luckysheetCellUpdate);
  const prevSheetId = usePrevious<string>(context.currentSheetId);
  const prevEditOrigin = usePrevious(context.formulaEditOrigin);
  const [isHidenRC, setIsHidenRC] = useState<boolean>(false);
  // the range holding the active cell: the last one (Ctrl+click adds ranges)
  const firstSelection = _.last(context.luckysheet_select_save);
  const row_index = firstSelection?.row_focus!;
  const col_index = firstSelection?.column_focus!;
  const preText = useRef("");
  const contextRef = useRef(context);
  contextRef.current = context;

  const inputBoxStyle = useMemo(() => {
    if (firstSelection && context.luckysheetCellUpdate.length > 0) {
      const flowdata = getFlowdata(context);
      if (!flowdata) return {};
      const style = getStyleByCell(
        context,
        flowdata,
        firstSelection.row_focus!,
        firstSelection.column_focus!
      );
      // the editor shows the cell's font, fill and (theme-adapted) colour
      const cell = flowdata[firstSelection.row_focus!]?.[
        firstSelection.column_focus!
      ] as { ff?: string | number; fs?: number | string; bg?: string } | null;
      const family = defaultFontFamily(context);
      const { background, ...text } = style;
      const fill = background ?? cell?.bg;
      return {
        fontFamily: cell?.ff
          ? `"${cellFontName(context, cell)}", ${family}`
          : family,
        fontSize: `${Number(cell?.fs) || context.defaultFontSize}pt`,
        ...text,
        ...(fill ? { backgroundColor: resolveCellFill(context, fill) } : null),
        ...(style.color || fill
          ? { color: resolveCellTextColor(context, style.color, fill) }
          : null),
      };
    }
    return {};
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [
    context.luckysheetfile,
    context.currentSheetId,
    context.luckysheetCellUpdate,
    firstSelection,
  ]);

  useLayoutEffect(() => {
    if (!context.allowEdit) {
      setContext((ctx) => {
        const flowdata = getFlowdata(ctx);
        if (!_.isNil(flowdata) && ctx.forceFormulaRef) {
          const value = getCellValue(row_index, col_index, flowdata, "f");
          createRangeHightlight(ctx, value);
        }
      });
    }
    if (firstSelection && context.luckysheetCellUpdate.length > 0) {
      if (refs.globalCache.doNotUpdateCell) {
        delete refs.globalCache.doNotUpdateCell;
        return;
      }
      if (
        _.isEqual(prevCellUpdate, context.luckysheetCellUpdate) &&
        (prevSheetId === context.currentSheetId ||
          // Point mode across sheets: the edit goes on
          context.formulaEditOrigin ||
          prevEditOrigin)
      ) {
        // data change by a collabrative update should not trigger this effect
        return;
      }
      const flowdata = getFlowdata(context);
      const cell = flowdata?.[row_index]?.[col_index];
      let html = "";
      if (cell && !refs.globalCache.overwriteCell) {
        if (isCellContentHidden(context, row_index, col_index)) {
          // Format Cells > Protection > Hidden on a protected sheet
          html = "";
        } else if (isInlineStringCell(cell)) {
          html = getInlineStringHTML(row_index, col_index, flowdata);
        } else if (cell.f) {
          html = cell.f.startsWith("=")
            ? getCellValue(row_index, col_index, flowdata, "f")
            : escapeHtml(cell.f);
          setContext((ctx) => {
            createRangeHightlight(ctx, html);
          });
        } else {
          html = escapeHtml(getCellEditText(row_index, col_index, flowdata));
        }
      }
      refs.globalCache.overwriteCell = false;
      if (!refs.globalCache.ignoreWriteCell) inputRef.current!.innerHTML = html;
      refs.globalCache.ignoreWriteCell = false;
      if (!refs.globalCache.doNotFocus) {
        setTimeout(() => {
          if (inputRef.current) moveToEnd(inputRef.current);
        });
      }
      delete refs.globalCache.doNotFocus;
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [
    context.luckysheetCellUpdate,
    context.luckysheetfile,
    context.currentSheetId,
    firstSelection,
  ]);

  useEffect(() => {
    if (_.isEmpty(context.luckysheetCellUpdate)) {
      if (inputRef.current) {
        inputRef.current.innerHTML = "";
      }
    }
  }, [context.luckysheetCellUpdate]);

  // an edit that ended on another sheet (Point mode across sheets) goes
  // back to the edited cell's sheet
  useEffect(() => {
    if (context.formulaEditOrigin && _.isEmpty(context.luckysheetCellUpdate)) {
      setContext((draftCtx) => {
        returnToEditSheet(draftCtx);
      });
    }
  }, [context.formulaEditOrigin, context.luckysheetCellUpdate, setContext]);

  // Hidden rows and columns cannot be edited through this overlay.
  useEffect(() => {
    setIsHidenRC(isShowHidenCR(context));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [context.luckysheet_select_save]);

  const formulaKeys = useFormulaEditorKeys(
    useCallback(() => inputRef.current, []),
    useCallback(() => refs.fxInput.current, [refs.fxInput])
  );

  const onKeyDown = useCallback(
    (e: React.KeyboardEvent<HTMLDivElement>) => {
      lastKeyDownEventRef.current = new KeyboardEvent(e.type, e.nativeEvent);
      preText.current = inputRef.current!.innerText;
      // if (
      //   $("#luckysheet-modal-dialog-mask").is(":visible") ||
      //   $(event.target).hasClass("luckysheet-mousedown-cancel") ||
      //   $(event.target).hasClass("formulaInputFocus")
      // ) {
      //   return;
      // }

      if (isComposingKey(e.nativeEvent)) return;
      if (formulaKeys.onKeyDown(e)) return;

      if (e.key === "Escape" && context.luckysheetCellUpdate.length > 0) {
        setContext((draftCtx) => {
          // Point mode across sheets: back to the edited cell's sheet
          returnToEditSheet(draftCtx, inputRef.current);
          cancelNormalSelected(draftCtx);
          scrollToActiveCell(draftCtx);
        });
        e.preventDefault();
      } else if (e.key === "Enter" && context.luckysheetCellUpdate.length > 0) {
        if (e.altKey || e.metaKey) {
          // Alt+Enter: a line break (a formula keeps the indentation)
          insertEditorLineBreak(inputRef.current);
          e.stopPropagation();
        }
      } else if (e.key === "Tab" && context.luckysheetCellUpdate.length > 0) {
        // committed (and moved, wrapping inside the selection) by the
        // global key handler; keep the focus in the sheet
        e.preventDefault();
      } else if (e.key === "F4" && context.luckysheetCellUpdate.length > 0) {
        e.preventDefault();
      } else if (
        (e.key === "ArrowUp" ||
          e.key === "ArrowDown" ||
          e.key === "ArrowLeft" ||
          e.key === "ArrowRight") &&
        context.luckysheetCellUpdate.length > 0
      ) {
        // Enter mode commits and Point mode picks a reference (both in the
        // global key handler): the caret must not move. Up/Down never move
        // the caret of the one-line editor.
        if (
          e.key === "ArrowUp" ||
          e.key === "ArrowDown" ||
          getEditorArrowAction(contextRef.current, e, inputRef.current) !==
            "caret"
        ) {
          e.preventDefault();
        }
      }
      // else if (
      //   e.key === "ArrowLeft" &&
      //   draftCtx.luckysheetCellUpdate.length > 0
      // ) {
      //   formulaMoveEvent("left", ctrlKey, shiftKey, event);
      // } else if (
      //   e.key === "ArrowRight" &&
      //   draftCtx.luckysheetCellUpdate.length > 0
      // ) {
      //   formulaMoveEvent("right", ctrlKey, shiftKey, event);
      // }
    },
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [context.luckysheetCellUpdate.length, formulaKeys, setContext]
  );

  const onChange = useCallback(
    (__: any, isBlur?: boolean) => {
      // leaving the editor changes nothing: its text was handled as it was
      // typed (or written by Point mode / the formula bar)
      if (isBlur) return;
      const kcode = lastKeyDownEventRef.current?.keyCode ?? 0;

      if (
        !kcode ||
        !(
          (kcode >= 112 && kcode <= 123) ||
          kcode <= 46 ||
          kcode === 144 ||
          kcode === 108
        ) ||
        kcode === 8 ||
        kcode === 32 ||
        kcode === 46
      ) {
        setContext((draftCtx) => {
          if (!isAllowEdit(draftCtx, activeCellRange(draftCtx))) {
            return;
          }
          handleFormulaInput(
            draftCtx,
            refs.fxInput.current,
            refs.cellInput.current!,
            kcode,
            preText.current
          );
          // Show dropdown when typing in cell
          draftCtx.dataVerificationDropDownList = true;
        });
      }
    },
    [refs.cellInput, refs.fxInput, setContext]
  );

  // Text that no key press announced (a character typed with Option on a Mac,
  // an Alt code, dictation, the emoji picker) starts an edit like typing.
  useEffect(() => {
    const el = inputRef.current;
    if (!el) return undefined;
    const onBeforeInput = (e: InputEvent) => {
      const ctx = contextRef.current;
      if (
        ctx.luckysheetCellUpdate.length > 0 ||
        !/^insert(Text|CompositionText|ReplacementText)$/.test(e.inputType)
      ) {
        return;
      }
      const active = activeCellRange(ctx);
      if (active.length === 0 || !isAllowEdit(ctx, active)) {
        e.preventDefault();
        setContext((draftCtx) => {
          checkProtection(draftCtx, "editCells", active);
        });
        return;
      }
      lastKeyDownEventRef.current = null;
      preText.current = "";
      setContext((draftCtx) => {
        if (draftCtx.luckysheetCellUpdate.length > 0) return;
        const [cell] = activeCellRange(draftCtx);
        draftCtx.luckysheetCellUpdate = [cell.row[0], cell.column[0]];
        setEditMode(draftCtx, "enter");
        // the editor receives the text itself
        refs.globalCache.ignoreWriteCell = true;
      });
    };
    el.addEventListener("beforeinput", onBeforeInput);
    return () => el.removeEventListener("beforeinput", onBeforeInput);
  }, [refs.globalCache, setContext]);

  const onPaste = useCallback(
    (e: React.ClipboardEvent<HTMLDivElement>) => {
      if (_.isEmpty(context.luckysheetCellUpdate)) {
        e.preventDefault();
      }
    },
    [context.luckysheetCellUpdate]
  );

  const cfg = context.config || {};
  const rowReadOnly: Record<number, number> = cfg.rowReadOnly || {};
  const colReadOnly: Record<number, number> = cfg.colReadOnly || {};

  const edit = !(
    (colReadOnly[col_index] || rowReadOnly[row_index]) &&
    context.allowEdit === true
  );

  return (
    <div
      className="luckysheet-input-box"
      style={
        // on another sheet (Point mode across sheets) the formula is edited
        // in the formula bar only, like Excel
        firstSelection &&
        !context.rangeDialog?.show &&
        getEditingSheetId(context) === context.currentSheetId
          ? {
              left: firstSelection.left,
              top: firstSelection.top,
              // a cell in the frozen panes stays put while the sheet scrolls
              ..._.pick(
                fixRowStyleOverflowInFreeze(
                  context,
                  row_index,
                  row_index,
                  refs.globalCache.freezen?.[context.currentSheetId]
                ),
                "top"
              ),
              ..._.pick(
                fixColumnStyleOverflowInFreeze(
                  context,
                  col_index,
                  col_index,
                  refs.globalCache.freezen?.[context.currentSheetId]
                ),
                "left"
              ),
              zIndex: _.isEmpty(context.luckysheetCellUpdate) ? -1 : 19,
              // the idle editor waits (focused) under the active cell; its frame
              // must not show through a transparent canvas
              opacity: _.isEmpty(context.luckysheetCellUpdate) ? 0 : 1,
              display: "block",
            }
          : { left: -10000, top: -10000, display: "block" }
      }
      onMouseDown={(e) => e.stopPropagation()}
      onMouseUp={(e) => {
        // a drag started on the grid (picking a range, moving a
        // reference's box) ends here too
        const ctx = contextRef.current;
        if (!ctx.luckysheet_scroll_status && !ctx.formulaCache.referenceDrag)
          e.stopPropagation();
      }}
    >
      <div
        className="luckysheet-input-box-inner"
        style={
          firstSelection
            ? {
                minWidth: firstSelection?.width || 0,
                minHeight: firstSelection?.height || 0,
                ...inputBoxStyle,
              }
            : {}
        }
      >
        <ContentEditable
          innerRef={(e) => {
            // @ts-ignore
            inputRef.current = e;
            refs.cellInput.current = e;
          }}
          className="luckysheet-cell-input"
          id="luckysheet-rich-text-editor"
          style={{
            transform: `scale(${context.zoomRatio})`,
            transformOrigin: "left top",
            width: `${100 / context.zoomRatio}%`,
            height: `${100 / context.zoomRatio}%`,
          }}
          onChange={onChange}
          onKeyDown={onKeyDown}
          onKeyUp={formulaKeys.onKeyUp}
          // clicking into the text switches to Edit mode
          onMouseDown={formulaKeys.onMouseDown}
          onMouseUp={formulaKeys.onMouseUp}
          onPaste={onPaste}
          allowEdit={edit ? !isHidenRC : edit}
        />
      </div>
      {document.activeElement === inputRef.current && (
        <>
          <FormulaSearch
            style={{
              top: (firstSelection?.height_move || 0) + 4,
            }}
            onSelectCandidate={formulaKeys.acceptCandidate}
          />
          <FormulaHint
            style={{
              top: (firstSelection?.height_move || 0) + 4,
            }}
            onSelectArgument={formulaKeys.selectArgument}
          />
        </>
      )}
    </div>
  );
};

export default InputBox;
