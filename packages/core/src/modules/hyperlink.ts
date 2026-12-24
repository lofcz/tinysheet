import _ from "lodash";
import { checkProtection } from "./protection";
import { Context, getFlowdata } from "../context";
import { getSheetIndex, isAllowEdit } from "../utils";
import { mergeBorder } from "./cell";
import { clearRangeFormats } from "./clearFormat";
import { peekCell } from "./dependencyGraph";
import { checkEditGuards } from "./extensions";
import {
  delFunctionGroup,
  execFunctionGroup,
  getcellrange,
  iscelldata,
} from "./formula";
import { selectRangesOnSheet } from "./goTo";
import { getInlineStringNoStyle, isInlineStringCell } from "./inline-string";
import { colLocation, getGridPoint, rowLocation } from "./location";
import type { SimpleRange } from "./navigation";
import { changeSheet } from "./sheet";
import { locale } from "../locale";
import { Cell, CellMatrix, GlobalCache } from "../types";

export function getCellRowColumn(
  ctx: Context,
  e: MouseEvent,
  container: HTMLDivElement,
  _scrollX?: HTMLDivElement,
  _scrollY?: HTMLDivElement
) {
  const flowdata = getFlowdata(ctx);
  if (flowdata == null) return undefined;
  const freeze =
    ctx.getRefs?.()?.globalCache.freezen?.[ctx.currentSheetId] ?? undefined;
  const { x, y } = getGridPoint(ctx, freeze, e, container);
  let r = rowLocation(y, ctx.visibledatarow)[2];
  let c = colLocation(x, ctx.visibledatacolumn)[2];

  const margeset = mergeBorder(ctx, flowdata, r, c);
  if (margeset) {
    [, , r] = margeset.row;
    [, , c] = margeset.column;
  }

  return { r, c };
}

export function getCellHyperlink(ctx: Context, r: number, c: number) {
  const sheetIndex = getSheetIndex(ctx, ctx.currentSheetId);
  if (sheetIndex != null) {
    return ctx.luckysheetfile[sheetIndex].hyperlink?.[`${r}_${c}`];
  }
  return undefined;
}

/** The text a cell offers as the text of its link. */
function linkTextOf(data: CellMatrix, r: number, c: number) {
  const cell = peekCell(data, r, c);
  if (isInlineStringCell(cell)) return getInlineStringNoStyle(r, c, data);
  return cell?.v == null ? "" : `${cell.v}`;
}

/**
 * Whether the link of a cell may be set or removed. On a protected sheet that
 * takes "Insert hyperlinks" and an unlocked cell (Excel).
 */
export function canChangeLink(ctx: Context, r: number, c: number) {
  const cell = [{ row: [r, r], column: [c, c] }];
  return (
    checkProtection(ctx, "insertHyperlinks") &&
    checkProtection(ctx, "editCells", cell) &&
    isAllowEdit(ctx, cell)
  );
}

export function saveHyperlink(
  ctx: Context,
  r: number,
  c: number,
  linkText: string,
  linkType: string,
  linkAddress: string
) {
  if (!canChangeLink(ctx, r, c)) return;
  const sheetIndex = getSheetIndex(ctx, ctx.currentSheetId);
  const flowdata = getFlowdata(ctx);
  if (sheetIndex != null && flowdata != null && linkType && linkAddress) {
    const shown = linkTextOf(flowdata, r, c);
    // an unchanged text keeps the number, formula or rich text behind it
    const text = linkText || linkAddress;
    const replaced = shown === "" || linkText !== shown;
    const refused =
      replaced &&
      checkEditGuards(ctx, [{ row: [r, r], column: [c, c] }], "edit");
    if (refused) {
      ctx.warnDialog = refused;
      return;
    }
    let cell = flowdata[r][c];
    if (cell == null) cell = {};
    _.set(ctx.luckysheetfile[sheetIndex], ["hyperlink", `${r}_${c}`], {
      linkType,
      linkAddress,
    });
    cell.fc = "rgb(0, 0, 255)";
    cell.un = 1;
    if (replaced) {
      delFunctionGroup(ctx, r, c);
      cell = _.omit(cell, ["f", "img", "qp"]) as Cell;
      const fa = (!isInlineStringCell(cell) && cell.ct?.fa) || "General";
      cell.ct = { fa, t: fa === "@" ? "s" : "g" };
      cell.v = text;
      cell.m = text;
    }
    cell.hl = { r, c, id: ctx.currentSheetId };
    flowdata[r][c] = cell;
    if (replaced) {
      execFunctionGroup(ctx, r, c, text);
      ctx.formulaCache.execFunctionGlobalData = null;
    }
    ctx.linkCard = undefined;
  }
}

/**
 * Excel's Remove Hyperlink: the link and the cell's formats go, like Clear
 * Hyperlinks plus Clear Formats.
 */
export function removeHyperlink(ctx: Context, r: number, c: number) {
  if (!canChangeLink(ctx, r, c)) return;
  const sheetIndex = getSheetIndex(ctx, ctx.currentSheetId);
  const flowdata = getFlowdata(ctx);
  if (flowdata != null && sheetIndex != null) {
    const hyperlink = _.omit(
      ctx.luckysheetfile[sheetIndex].hyperlink,
      `${r}_${c}`
    );
    _.set(ctx.luckysheetfile[sheetIndex], "hyperlink", hyperlink);
    const cell = flowdata[r][c];
    const { rs = 1, cs = 1 } = cell?.mc ?? {};
    clearRangeFormats(ctx, { row: [r, r + rs - 1], column: [c, c + cs - 1] });
    delete flowdata[r][c]?.hl;
  }
  ctx.linkCard = undefined;
}

export function showLinkCard(
  ctx: Context,
  r: number,
  c: number,
  isEditing = false,
  isMouseDown = false
) {
  if (ctx.linkCard?.selectingCellRange) return;
  if (`${r}_${c}` === ctx.linkCard?.rc) return;
  const link = getCellHyperlink(ctx, r, c);
  // read without drafting: a draft row read makes immer copy every row
  const flowdata = getFlowdata(ctx);
  if (
    !isEditing &&
    link == null &&
    (isMouseDown ||
      !ctx.linkCard?.isEditing ||
      ctx.linkCard.sheetId !== ctx.currentSheetId)
  ) {
    ctx.linkCard = undefined;
    return;
  }
  if (
    isEditing ||
    (link != null && (!ctx.linkCard?.isEditing || isMouseDown)) ||
    ctx.linkCard?.sheetId !== ctx.currentSheetId
  ) {
    const col_pre = c - 1 === -1 ? 0 : ctx.visibledatacolumn[c - 1];
    const row = ctx.visibledatarow[r];
    ctx.linkCard = {
      sheetId: ctx.currentSheetId,
      r,
      c,
      rc: `${r}_${c}`,
      originText: flowdata ? linkTextOf(flowdata, r, c) : "",
      originType: link?.linkType || "webpage",
      originAddress: link?.linkAddress || "",
      position: {
        cellLeft: col_pre,
        cellBottom: row,
      },
      isEditing,
    };
  }
}

/**
 * The URL a web link opens: http, https, mailto and ftp addresses as they
 * are, others with https://. Null for an address with another scheme or
 * that is no URL.
 */
function webLinkUrl(address: string): string | null {
  const text = address.trim();
  const hasScheme = /^(?:https?|ftp):\/\/|^mailto:/i.test(text);
  if (!hasScheme && /^[a-z][a-z0-9+.-]*:\/\//i.test(text)) return null;
  const url = hasScheme ? text : `https://${text}`;
  let parsed: URL;
  try {
    parsed = new URL(url);
  } catch {
    return null;
  }
  if (parsed.protocol === "mailto:") return parsed.pathname ? url : null;
  // (the host is in its ASCII form)
  const host = /^(?:\[[0-9a-f:.]+\]|[\w.-]*[a-z0-9][\w.-]*)$/i;
  return host.test(parsed.hostname) ? url : null;
}

/** A hidden sheet is shown by Unhide only, not by a link to it. */
function isSheetHidden(ctx: Context, sheetId: string) {
  return ctx.luckysheetfile.some((f) => f.id === sheetId && f.hide === 1);
}

export function goToLink(
  ctx: Context,
  r: number,
  c: number,
  linkType: string,
  linkAddress: string,
  _scrollbarX?: HTMLDivElement,
  _scrollbarY?: HTMLDivElement
) {
  const currSheetIndex = getSheetIndex(ctx, ctx.currentSheetId);
  if (currSheetIndex == null) return;
  if (ctx.luckysheetfile[currSheetIndex].hyperlink?.[`${r}_${c}`] == null) {
    return;
  }
  if (linkType === "webpage") {
    const url = webLinkUrl(linkAddress);
    if (url) window.open(url, "_blank", "noopener");
  } else if (linkType === "sheet") {
    let sheetId;
    _.forEach(ctx.luckysheetfile, (f) => {
      if (linkAddress.toLowerCase() === f.name.toLowerCase()) {
        sheetId = f.id;
      }
    });
    if (sheetId == null || isSheetHidden(ctx, sheetId)) return;
    changeSheet(ctx, sheetId);
  } else {
    const range = _.cloneDeep(getcellrange(ctx, linkAddress));
    if (range == null) return;
    if (range.sheetId && isSheetHidden(ctx, range.sheetId)) return;
    selectRangesOnSheet(ctx, range.sheetId || ctx.currentSheetId, [
      range as SimpleRange,
    ]);
  }
  ctx.linkCard = undefined;
}

export function isLinkValid(
  ctx: Context,
  linkType: string,
  linkAddress: string
) {
  if (!linkAddress) return { isValid: false, tooltip: "" };
  const { insertLink } = locale(ctx);
  if (linkType === "webpage") {
    if (!webLinkUrl(linkAddress))
      return { isValid: false, tooltip: insertLink.tooltipInfo1 };
  }
  if (linkType === "cellrange" && !iscelldata(linkAddress)) {
    return { isValid: false, tooltip: insertLink.invalidCellRangeTip };
  }
  return { isValid: true, tooltip: "" };
}

export function onRangeSelectionModalMoveStart(
  ctx: Context,
  globalCache: GlobalCache,
  e: MouseEvent
) {
  const box = document.querySelector(
    "div.fortune-link-modify-modal.range-selection-modal"
  ) as HTMLDivElement;
  if (!box) return;
  const { width, height } = box.getBoundingClientRect();
  const left = box.offsetLeft;
  const top = box.offsetTop;
  const initialPosition = { left, top, width, height };
  _.set(globalCache, "linkCard.rangeSelectionModal", {
    cursorMoveStartPosition: {
      x: e.pageX,
      y: e.pageY,
    },
    initialPosition,
  });
}

export function onRangeSelectionModalMove(
  globalCache: GlobalCache,
  e: MouseEvent
) {
  const moveProps = globalCache.linkCard?.rangeSelectionModal;
  if (moveProps == null) return;
  const modal = document.querySelector(
    "div.fortune-link-modify-modal.range-selection-modal"
  );
  if (modal == null) return;
  const { x: startX, y: startY } = moveProps.cursorMoveStartPosition!;
  let { top, left } = moveProps.initialPosition!;
  left += e.pageX - startX;
  top += e.pageY - startY;
  if (top < 0) top = 0;
  (modal as HTMLDivElement).style.left = `${left}px`;
  (modal as HTMLDivElement).style.top = `${top}px`;
}

export function onRangeSelectionModalMoveEnd(globalCache: GlobalCache) {
  _.set(globalCache, "linkCard.rangeSelectionModal", undefined);
}
