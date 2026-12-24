import _ from "lodash";
import {
  checkProtection,
  getSheetProtection,
  isProtectionActionAllowed,
} from "./protection";
import { mergeBorder } from "./cell";
import { peek, peekCell } from "./dependencyGraph";

import { Context, getFlowdata } from "../context";
import { CellMatrix, CommentBox, GlobalCache } from "../types";
import { getCellRowColumn } from "./hyperlink";
import { isAllowEdit } from "../utils";

export function getArrowCanvasSize(
  fromX: number,
  fromY: number,
  toX: number,
  toY: number
) {
  let left = toX - 5;

  if (fromX < toX) {
    left = fromX - 5;
  }

  let top = toY - 5;

  if (fromY < toY) {
    top = fromY - 5;
  }

  const width = Math.abs(fromX - toX) + 10;
  const height = Math.abs(fromY - toY) + 10;

  let x1 = width - 5;
  let x2 = 5;

  if (fromX < toX) {
    x1 = 5;
    x2 = width - 5;
  }

  let y1 = height - 5;
  let y2 = 5;

  if (fromY < toY) {
    y1 = 5;
    y2 = height - 5;
  }

  return { left, top, width, height, fromX: x1, fromY: y1, toX: x2, toY: y2 };
}

export function drawArrow(
  rc: string,
  {
    left,
    top,
    width,
    height,
    fromX,
    fromY,
    toX,
    toY,
  }: {
    left: number;
    top: number;
    width: number;
    height: number;
    fromX: number;
    fromY: number;
    toX: number;
    toY: number;
  },
  color?: string,
  theta?: number,
  headlen?: number
) {
  const canvas = document.getElementById(
    `arrowCanvas-${rc}`
  ) as HTMLCanvasElement | null;
  const ctx = canvas?.getContext("2d");
  if (!canvas || !ctx) return;
  canvas.style.width = `${width}px`;
  canvas.style.height = `${height}px`;
  canvas.width = width;
  canvas.height = height;
  canvas.style.left = `${left}px`;
  canvas.style.top = `${top}px`;
  const { width: canvasWidth, height: canvasHeight } =
    canvas.getBoundingClientRect();
  ctx.clearRect(0, 0, canvasWidth, canvasHeight);
  theta = theta || 30;
  headlen = headlen || 6;
  // width = width || 1;
  const arrowWidth = 1;
  // follow the theme: --fortune-note-arrow is set on the workbook container
  color =
    color ||
    (typeof getComputedStyle === "function"
      ? getComputedStyle(canvas).getPropertyValue("--fortune-note-arrow").trim()
      : "") ||
    "#000";

  const angle = (Math.atan2(fromY - toY, fromX - toX) * 180) / Math.PI;
  const angle1 = ((angle + theta) * Math.PI) / 180;
  const angle2 = ((angle - theta) * Math.PI) / 180;
  const topX = headlen * Math.cos(angle1);
  const topY = headlen * Math.sin(angle1);
  const botX = headlen * Math.cos(angle2);
  const botY = headlen * Math.sin(angle2);

  ctx.save();
  ctx.beginPath();

  let arrowX = fromX - topX;
  let arrowY = fromY - topY;

  ctx.moveTo(arrowX, arrowY);
  ctx.moveTo(fromX, fromY);
  ctx.lineTo(toX, toY);

  ctx.lineWidth = arrowWidth;
  ctx.strokeStyle = color;
  ctx.stroke();

  arrowX = toX + topX;
  arrowY = toY + topY;
  ctx.moveTo(arrowX, arrowY);
  ctx.lineTo(toX, toY);
  arrowX = toX + botX;
  arrowY = toY + botY;
  ctx.lineTo(arrowX, arrowY);

  ctx.fillStyle = color;
  ctx.fill();
  ctx.restore();
}

type CommentBoxProps = {
  defaultWidth: number;
  defaultHeight: number;
  currentObj: null;
  currentWinW: null;
  currentWinH: null;
  resize: null;
  resizeXY: null;
  move: boolean;
  moveXY: object | null;
  cursorStartPosition: { x: number; y: number } | null;
};

export const commentBoxProps: CommentBoxProps = {
  defaultWidth: 144,
  defaultHeight: 84,
  currentObj: null,
  currentWinW: null,
  currentWinH: null,
  resize: null,
  resizeXY: null,
  move: false,
  moveXY: null,
  cursorStartPosition: null,
};

export function getCellTopRightPostion(
  ctx: Context,
  flowdata: CellMatrix,
  r: number,
  c: number
) {
  // let row = ctx.visibledatarow[r];
  let row_pre = r - 1 === -1 ? 0 : ctx.visibledatarow[r - 1];
  let col = ctx.visibledatacolumn[c];
  //  let col_pre = c - 1 === -1 ? 0 : ctx.visibledatacolumn[c - 1];

  const margeset = mergeBorder(ctx, flowdata, r, c);
  if (margeset) {
    // row = margeset.row[1];
    [row_pre] = margeset.row;
    // col_pre = margeset.column[0];
    [, col] = margeset.column;
  }

  const toX = col;
  const toY = row_pre;
  return { toX, toY };
}

export function getCommentBoxByRC(
  ctx: Context,
  flowdata: CellMatrix,
  r: number,
  c: number
) {
  const comment = flowdata[r]?.[c]?.ps;
  const { toX, toY } = getCellTopRightPostion(ctx, flowdata, r, c);
  // let scrollLeft = $("#luckysheet-cell-main").scrollLeft();
  // let scrollTop = $("#luckysheet-cell-main").scrollTop();

  // if(luckysheetFreezen.freezenverticaldata != null && toX < (luckysheetFreezen.freezenverticaldata[0] - luckysheetFreezen.freezenverticaldata[2])){
  //     toX += scrollLeft;
  // }
  // if(luckysheetFreezen.freezenhorizontaldata != null && toY < (luckysheetFreezen.freezenhorizontaldata[0] - luckysheetFreezen.freezenhorizontaldata[2])){
  //     toY += scrollTop;
  // }
  const left =
    comment?.left == null
      ? toX + 18 * ctx.zoomRatio
      : comment.left * ctx.zoomRatio;
  let top =
    comment?.top == null
      ? toY - 18 * ctx.zoomRatio
      : comment.top * ctx.zoomRatio;
  const width =
    comment?.width == null
      ? commentBoxProps.defaultWidth * ctx.zoomRatio
      : comment.width * ctx.zoomRatio;
  const height =
    comment?.height == null
      ? commentBoxProps.defaultHeight * ctx.zoomRatio
      : comment.height * ctx.zoomRatio;
  const value = comment?.value == null ? "" : comment.value;

  if (top < 0) {
    top = 2;
  }
  const size = getArrowCanvasSize(left, top, toX, toY);
  const rc = `${r}_${c}`;
  return { r, c, rc, left, top, width, height, value, size, autoFocus: false };
}

const NOTE_BLOCKS = new Set(["DIV", "P", "LI"]);

/** What noteElementText reads of a node, so saved markup needs no DOM. */
type NoteNode = {
  nodeType: number;
  nodeName: string;
  nodeValue: string | null;
  childNodes: { forEach: (callback: (node: NoteNode) => void) => void };
  lastChild: NoteNode | null;
};

/** Text of a note editor: blocks and `<br>` are line breaks. */
function noteElementText(root: NoteNode) {
  let out = "";
  let started = false;
  let breakBefore = false;
  const openLine = () => {
    if (breakBefore) out += "\n";
    breakBefore = false;
    started = true;
  };
  const walk = (parent: NoteNode) => {
    parent.childNodes.forEach((node) => {
      if (node.nodeType === 3) {
        if (!node.nodeValue) return;
        openLine();
        out += node.nodeValue;
      } else if (node.nodeName === "BR") {
        openLine();
        // a trailing <br> only keeps its line open
        if (node !== parent.lastChild) out += "\n";
      } else if (NOTE_BLOCKS.has(node.nodeName)) {
        breakBefore ||= started;
        walk(node);
        breakBefore ||= started;
      } else {
        walk(node);
      }
    });
  };
  walk(root);
  return out.replace(/\u00a0/g, " ");
}

class MarkupNode implements NoteNode {
  childNodes: MarkupNode[] = [];

  constructor(
    public nodeName: string,
    public nodeValue: string | null = null
  ) {}

  get nodeType() {
    return this.nodeValue == null ? 1 : 3;
  }

  get lastChild() {
    return this.childNodes[this.childNodes.length - 1] ?? null;
  }
}

const NAMED_REFERENCES: Record<string, string> = {
  amp: "&",
  lt: "<",
  gt: ">",
  quot: '"',
  nbsp: "\u00a0",
};

function decodeReferences(text: string) {
  return text.replace(
    /&(?:#x([\da-f]+)|#(\d+)|(amp|lt|gt|quot|nbsp));?/gi,
    (_all, hex?: string, decimal?: string, name?: string) => {
      if (name) return NAMED_REFERENCES[name.toLowerCase()];
      const code = hex ? parseInt(hex, 16) : Number(decimal);
      const valid =
        code > 0 && code <= 0x10ffff && !(code >= 0xd800 && code <= 0xdfff);
      return valid ? String.fromCodePoint(code) : "\ufffd";
    }
  );
}

/** End of the tag whose name ends at `from`: after its `>`, quotes skipped. */
function tagEnd(html: string, from: number) {
  let afterEquals = false;
  for (let i = from; i < html.length; i += 1) {
    const ch = html[i];
    if (ch === ">") return i + 1;
    if (afterEquals && (ch === '"' || ch === "'")) {
      i = html.indexOf(ch, i + 1);
      if (i < 0) return html.length;
    }
    if (!/\s/.test(ch)) afterEquals = ch === "=";
  }
  return html.length;
}

/** Browsers stop nesting here too; deeper elements become siblings. */
const MAX_MARKUP_DEPTH = 512;

/** The elements and texts of a note's saved markup. */
function parseNoteMarkup(markup: string) {
  const html = markup.replace(/\r\n?/g, "\n").replace(/\0/g, "");
  const root = new MarkupNode("BODY");
  const stack = [root];
  const open = new Map<string, number>();
  const append = (node: MarkupNode) =>
    stack[stack.length - 1].childNodes.push(node);
  const close = (name: string) => {
    if (!open.get(name)) return;
    let closed: string;
    do {
      closed = stack.pop()!.nodeName;
      open.set(closed, open.get(closed)! - 1);
    } while (closed !== name);
  };
  const tag = /<(\/?)([a-z][^\s/>]*)|<[!?/]/gi;
  let at = 0;
  const text = (end: number) => {
    if (end > at)
      append(new MarkupNode("#text", decodeReferences(html.slice(at, end))));
  };
  for (let m = tag.exec(html); m; m = tag.exec(html)) {
    text(m.index);
    const name = m[2]?.toUpperCase();
    if (!name) {
      const comment = html.startsWith("<!--", m.index);
      const end = html.indexOf(comment ? "-->" : ">", m.index + 2);
      append(new MarkupNode("#comment"));
      at = end < 0 ? html.length : end + (comment ? 3 : 1);
    } else {
      at = tagEnd(html, m.index + m[0].length);
      if (name === "BR") {
        append(new MarkupNode("BR"));
      } else if (m[1]) {
        // an end tag without its paragraph makes an empty one
        if (name === "P" && !open.get("P")) append(new MarkupNode("P"));
        close(name);
      } else {
        // a paragraph ends where the next block starts
        if (NOTE_BLOCKS.has(name)) close("P");
        const node = new MarkupNode(name);
        append(node);
        if (stack.length < MAX_MARKUP_DEPTH) {
          stack.push(node);
          open.set(name, (open.get(name) ?? 0) + 1);
        }
      }
    }
    tag.lastIndex = at;
  }
  text(html.length);
  return root;
}

const NOTE_MARKUP = /<br\s*\/?>|<\/?div\b|&(?:nbsp|amp|lt|gt);/i;

/**
 * Text of a note. Notes are plain text; values saved by older versions hold
 * the markup of the note editor (`<br>`, `<div>`, character references).
 */
export function notePlainText(value: unknown) {
  const text = String(value ?? "");
  return NOTE_MARKUP.test(text)
    ? noteElementText(parseNoteMarkup(`<div>${text}</div>`))
    : text;
}

/** Notes are objects: "Edit objects" decides, not the lock of their cell. */
export function canEditNotes(
  ctx: Context,
  sheetId: string = ctx.currentSheetId
) {
  const protection = getSheetProtection(ctx, sheetId);
  return (
    ctx.allowEdit !== false &&
    (!protection || isProtectionActionAllowed(protection, "editObjects"))
  );
}

/** The sheet of an open note: it is still open when another sheet is shown. */
const noteSheets = new WeakMap<object, string>();

function openNoteEditor(ctx: Context, box: CommentBox) {
  noteSheets.set(box, ctx.currentSheetId);
  ctx.editingCommentBox = box;
}

export function setEditingComment(
  ctx: Context,
  flowdata: CellMatrix,
  r: number,
  c: number
) {
  openNoteEditor(ctx, getCommentBoxByRC(ctx, flowdata, r, c));
}

export function removeEditingComment(ctx: Context, globalCache: GlobalCache) {
  const { editingCommentBoxEle } = globalCache;
  const box = ctx.editingCommentBox && peek(ctx.editingCommentBox);
  const sheetId = (box && noteSheets.get(box)) ?? ctx.currentSheetId;
  ctx.editingCommentBox = undefined;
  let r: any = editingCommentBoxEle?.dataset.r;
  let c: any = editingCommentBoxEle?.dataset.c;
  if (!r || !c || !editingCommentBoxEle) return;
  r = parseInt(r, 10);
  c = parseInt(c, 10);
  const value = noteElementText(editingCommentBoxEle);
  const flowdata = getFlowdata(ctx, sheetId);
  globalCache.editingCommentBoxEle = undefined;
  if (!flowdata || !canEditNotes(ctx, sheetId)) return;
  if (value === notePlainText(flowdata[r]?.[c]?.ps?.value)) return;

  if (ctx.hooks.beforeUpdateComment?.(r, c, value) === false) {
    return;
  }

  //  const prevCell = _.cloneDeep(flowdata?.[r][c]) || {};
  const cell = flowdata[r]?.[c];
  if (!cell?.ps) return;

  const oldValue = cell.ps.value;
  cell.ps.value = value;
  if (!cell.ps.isShow && sheetId === ctx.currentSheetId) {
    ctx.commentBoxes = _.filter(ctx.commentBoxes, (v) => v.rc !== `${r}_${c}`);
  }

  if (ctx.hooks.afterUpdateComment) {
    setTimeout(() => {
      ctx.hooks.afterUpdateComment?.(r, c, oldValue, value);
    });
  }
}

export function newComment(
  ctx: Context,
  globalCache: GlobalCache,
  r: number,
  c: number
) {
  if (!checkProtection(ctx, "editObjects")) return;
  // if(!checkProtectionAuthorityNormal(Store.currentSheetId, "editObjects")){
  //     return;
  // }
  // notes are objects: Edit Objects decides, not the cell's lock
  const allowEdit = isAllowEdit(ctx, undefined, true);
  if (!allowEdit) return;
  if (ctx.hooks.beforeInsertComment?.(r, c) === false) {
    return;
  }
  removeEditingComment(ctx, globalCache);
  const flowdata = getFlowdata(ctx);
  if (!flowdata) return;

  let cell = flowdata[r][c];
  if (cell == null) {
    cell = {};
    flowdata[r][c] = cell;
  }
  cell.ps = {
    left: null,
    top: null,
    width: null,
    height: null,
    value: "",
    isShow: false,
  };
  openNoteEditor(ctx, {
    ...getCommentBoxByRC(ctx, flowdata, r, c),
    autoFocus: true,
  });

  if (ctx.hooks.afterInsertComment) {
    setTimeout(() => {
      ctx.hooks.afterInsertComment?.(r, c);
    });
  }
}

export function editComment(
  ctx: Context,
  globalCache: GlobalCache,
  r: number,
  c: number
) {
  if (!checkProtection(ctx, "editObjects")) return;
  // if(!checkProtectionAuthorityNormal(Store.currentSheetId, "editObjects")){
  //     return;
  // }
  // notes are objects: Edit Objects decides, not the cell's lock
  const allowEdit = isAllowEdit(ctx, undefined, true);
  if (!allowEdit) return;
  const flowdata = getFlowdata(ctx);
  removeEditingComment(ctx, globalCache);
  const comment = flowdata?.[r][c]?.ps;
  const commentBoxes = _.concat(ctx.commentBoxes, ctx.editingCommentBox);
  if (_.findIndex(commentBoxes, (v) => v?.rc === `${r}_${c}`) !== -1) {
    const editCommentBox = document.getElementById(
      `comment-editor-${r}_${c}`
    ) as HTMLDivElement;
    editCommentBox?.focus();
  }
  if (comment) {
    openNoteEditor(ctx, {
      ...getCommentBoxByRC(ctx, flowdata, r, c),
      autoFocus: true,
    });
  }
}

export function deleteComment(
  ctx: Context,
  globalCache: GlobalCache,
  r: number,
  c: number
) {
  if (!checkProtection(ctx, "editObjects")) return;
  // if(!checkProtectionAuthorityNormal(Store.currentSheetId, "editObjects")){
  //     return;
  // }
  // notes are objects: Edit Objects decides, not the cell's lock
  const allowEdit = isAllowEdit(ctx, undefined, true);
  if (!allowEdit) return;
  if (ctx.hooks.beforeDeleteComment?.(r, c) === false) {
    return;
  }

  const flowdata = getFlowdata(ctx);
  if (!flowdata) return;

  const cell = flowdata[r][c];
  if (!cell) return;
  cell.ps = undefined;
  // its box goes too, an edit in it is given up
  const rc = `${r}_${c}`;
  if (ctx.editingCommentBox?.rc === rc) {
    ctx.editingCommentBox = undefined;
    globalCache.editingCommentBoxEle = undefined;
  }
  if (ctx.hoveredCommentBox?.rc === rc) ctx.hoveredCommentBox = undefined;

  if (ctx.hooks.afterDeleteComment) {
    setTimeout(() => {
      ctx.hooks.afterDeleteComment?.(r, c);
    });
  }
}

export function showComments(
  ctx: Context,
  commentShowCells: { r: number; c: number }[]
) {
  const flowdata = getFlowdata(ctx);
  if (flowdata) {
    const commentBoxes = commentShowCells.map(({ r, c }) =>
      getCommentBoxByRC(ctx, flowdata, r, c)
    );
    ctx.commentBoxes = commentBoxes;
  }
}

/**
 * Whether a note is shown. In a read-only workbook that is the view of this
 * user only: the workbook does not change.
 */
export function isNoteShown(ctx: Context, r: number, c: number) {
  return ctx.allowEdit === false
    ? !!ctx.commentBoxes?.some((box) => box.r === r && box.c === c)
    : !!peekCell(getFlowdata(ctx), r, c)?.ps?.isShow;
}

export function showHideComment(
  ctx: Context,
  globalCache: GlobalCache,
  r: number,
  c: number
) {
  const flowdata = getFlowdata(ctx);
  const comment = flowdata?.[r][c]?.ps;
  if (!comment) return;
  const isShow = isNoteShown(ctx, r, c);
  if (isShow) {
    ctx.commentBoxes = _.filter(ctx.commentBoxes, (v) => v.rc !== `${r}_${c}`);
  } else if (ctx.allowEdit === false) {
    ctx.commentBoxes = [
      ...(ctx.commentBoxes ?? []),
      getCommentBoxByRC(ctx, flowdata, r, c),
    ];
  }
  if (ctx.allowEdit !== false) comment.isShow = !isShow;
}

export function showHideAllComments(ctx: Context) {
  const flowdata = getFlowdata(ctx);
  if (!flowdata) return;

  let isAllShow = true;
  const allComments = [];
  // the view of this user only in a read-only workbook (see isNoteShown)
  const view =
    ctx.allowEdit === false ? new Set(_.map(ctx.commentBoxes, "rc")) : null;

  for (let r = 0; r < flowdata.length; r += 1) {
    for (let c = 0; c < flowdata[0].length; c += 1) {
      // read without drafting: a draft row read makes immer copy every row
      const cell = peekCell(flowdata, r, c);
      if (cell?.ps) {
        allComments.push({ r, c });

        if (view ? !view.has(`${r}_${c}`) : !cell.ps.isShow) {
          isAllShow = false;
        }
      }
    }
  }

  if (view) {
    showComments(ctx, isAllShow ? [] : allComments);
    return;
  }

  const rcs = [];
  if (allComments.length > 0) {
    if (isAllShow) {
      for (let i = 0; i < allComments.length; i += 1) {
        const { r, c } = allComments[i];
        const comment = flowdata[r][c]?.ps;

        if (comment?.isShow) {
          comment.isShow = false;
          rcs.push(`${r}_${c}`);
        }
      }
      ctx.commentBoxes = [];
    } else {
      for (let i = 0; i < allComments.length; i += 1) {
        const { r, c } = allComments[i];
        const comment = flowdata[r][c]?.ps;

        if (comment && !comment.isShow) {
          comment.isShow = true;
        }
      }
    }
  }
}

// show comment when mouse is over cell with comment
export function overShowComment(
  ctx: Context,
  e: MouseEvent,
  _scrollX: HTMLDivElement | undefined,
  _scrollY: HTMLDivElement | undefined,
  container: HTMLDivElement
) {
  const flowdata = getFlowdata(ctx);
  const at = getCellRowColumn(ctx, e, container);
  if (!flowdata || !at) return;
  const { r, c } = at;
  const margeset = mergeBorder(ctx, flowdata, r, c);
  const rc = `${r}_${c}`;

  // read without drafting: a draft row read makes immer copy every row
  const comment = peekCell(flowdata, r, c)?.ps;
  if (
    comment == null ||
    isNoteShown(ctx, r, c) ||
    _.findIndex(ctx.commentBoxes, (v) => v.rc === rc) !== -1 ||
    ctx.editingCommentBox?.rc === rc
  ) {
    ctx.hoveredCommentBox = undefined;
    return;
  }
  if (ctx.hoveredCommentBox?.rc === rc) return;

  // let row = ctx.visibledatarow[row_index];
  let row_pre = r - 1 === -1 ? 0 : ctx.visibledatarow[r - 1];
  let col = ctx.visibledatacolumn[c];
  // let col_pre = col_index - 1 === -1 ? 0 : ctx.visibledatacolumn[col_index - 1];

  if (margeset) {
    //  [, row] = margeset.row;
    [row_pre] = margeset.row;

    [, col] = margeset.column;
    //  [col_pre] = margeset.column;
  }

  const toX = col;
  const toY = row_pre;

  const left =
    comment.left == null
      ? toX + 18 * ctx.zoomRatio
      : comment.left * ctx.zoomRatio;
  let top =
    comment.top == null
      ? toY - 18 * ctx.zoomRatio
      : comment.top * ctx.zoomRatio;

  if (top < 0) {
    top = 2;
  }

  const width =
    comment.width == null
      ? commentBoxProps.defaultWidth * ctx.zoomRatio
      : comment.width * ctx.zoomRatio;
  const height =
    comment.height == null
      ? commentBoxProps.defaultHeight * ctx.zoomRatio
      : comment.height * ctx.zoomRatio;
  const size = getArrowCanvasSize(left, top, toX, toY);
  const value = comment.value == null ? "" : comment.value;

  ctx.hoveredCommentBox = {
    r,
    c,
    rc,
    left,
    top,
    width,
    height,
    size,
    value,
    autoFocus: false,
  };
}

export function getCommentBoxPosition(commentId: string) {
  const box = document.getElementById(commentId);
  if (!box) return undefined;
  const { width, height } = box.getBoundingClientRect();
  const left = box.offsetLeft;
  const top = box.offsetTop;
  return { left, top, width, height };
}

/** Esc while a note box is moved or resized: it goes back (Excel). */
export function cancelCommentBoxDrag(globalCache: GlobalCache) {
  const commentBox = globalCache.commentBox;
  const id = commentBox?.movingId ?? commentBox?.resizingId;
  if (!commentBox || !id) return false;
  const box = document.getElementById(id);
  const start = commentBox.boxInitialPosition;
  if (box && start) {
    box.style.left = `${start.left}px`;
    box.style.top = `${start.top}px`;
    if (commentBox.resizingId) {
      box.style.width = `${start.width}px`;
      box.style.height = `${start.height}px`;
    }
  }
  commentBox.movingId = undefined;
  commentBox.resizingId = undefined;
  return true;
}

export function onCommentBoxResizeStart(
  ctx: Context,
  globalCache: GlobalCache,
  e: MouseEvent,
  { r, c, rc }: { r: number; c: number; rc: string },
  resizingId: string,
  resizingSide: string
) {
  const position = canEditNotes(ctx) && getCommentBoxPosition(resizingId);
  if (position) {
    _.set(globalCache, "commentBox", {
      cursorMoveStartPosition: {
        x: e.pageX,
        y: e.pageY,
      },
      resizingId,
      resizingSide,
      commentRC: { r, c, rc },
      boxInitialPosition: position,
    });
  }
}

export function onCommentBoxResize(
  ctx: Context,
  globalCache: GlobalCache,
  e: MouseEvent
) {
  const commentBox = globalCache?.commentBox;
  if (commentBox?.resizingId && commentBox.resizingSide) {
    const box = document.getElementById(commentBox.resizingId);
    const { x: startX, y: startY } = commentBox.cursorMoveStartPosition!;
    let { top, left, width, height } = commentBox.boxInitialPosition!;
    const dx = e.pageX - startX;
    const dy = e.pageY - startY;
    const minHeight = 60 * ctx.zoomRatio;
    const minWidth = 1.5 * 60 * ctx.zoomRatio;
    if (["lm", "lt", "lb"].includes(commentBox.resizingSide)) {
      if (width - dx < minWidth) {
        left += width - minWidth;
        width = minWidth;
      } else {
        left += dx;
        width -= dx;
      }
      if (left < 0) left = 0;
      (box as HTMLDivElement).style.left = `${left}px`;
    }
    if (["rm", "rt", "rb"].includes(commentBox.resizingSide)) {
      width = width + dx < minWidth ? minWidth : width + dx;
    }
    if (["mt", "lt", "rt"].includes(commentBox.resizingSide)) {
      if (height - dy < minHeight) {
        top += height - minHeight;
        height = minHeight;
      } else {
        top += dy;
        height -= dy;
      }
      if (top < 0) top = 0;
      (box as HTMLDivElement).style.top = `${top}px`;
    }
    if (["mb", "lb", "rb"].includes(commentBox.resizingSide)) {
      height = height + dy < minHeight ? minHeight : height + dy;
    }
    (box as HTMLDivElement).style.width = `${width}px`;
    (box as HTMLDivElement).style.height = `${height}px`;
    return true;
  }
  return false;
}

export function onCommentBoxResizeEnd(ctx: Context, globalCache: GlobalCache) {
  if (globalCache.commentBox?.resizingId) {
    const {
      resizingId,
      commentRC: { r, c },
      boxInitialPosition,
    } = globalCache.commentBox;
    globalCache.commentBox.resizingId = undefined;
    const position = getCommentBoxPosition(resizingId);
    if (position && !_.isEqual(position, boxInitialPosition)) {
      const { top, left, width, height } = position;
      const flowdata = getFlowdata(ctx);
      const cell = flowdata?.[r][c];
      if (!flowdata || !cell?.ps) return;
      cell.ps.left = left / ctx.zoomRatio;
      cell.ps.top = top / ctx.zoomRatio;
      cell.ps.width = width / ctx.zoomRatio;
      cell.ps.height = height / ctx.zoomRatio;
      setEditingComment(ctx, flowdata, r, c);
    }
  }
}

export function onCommentBoxMoveStart(
  ctx: Context,
  globalCache: GlobalCache,
  e: MouseEvent,
  { r, c, rc }: { r: number; c: number; rc: string },
  movingId: string
) {
  const position = canEditNotes(ctx) && getCommentBoxPosition(movingId);
  if (position) {
    const { top, left } = position;
    _.set(globalCache, "commentBox", {
      cursorMoveStartPosition: {
        x: e.pageX,
        y: e.pageY,
      },
      movingId,
      commentRC: { r, c, rc },
      boxInitialPosition: { left, top },
    });
  }
}

export function onCommentBoxMove(
  ctx: Context,
  globalCache: GlobalCache,
  e: MouseEvent
) {
  const commentBox = globalCache?.commentBox;
  if (commentBox?.movingId) {
    const box = document.getElementById(commentBox.movingId);
    const { x: startX, y: startY } = commentBox.cursorMoveStartPosition!;
    let { top, left } = commentBox.boxInitialPosition!;
    left += e.pageX - startX;
    top += e.pageY - startY;
    if (top < 0) top = 0;
    (box as HTMLDivElement).style.left = `${left}px`;
    (box as HTMLDivElement).style.top = `${top}px`;
    return true;
  }
  return false;
}

export function onCommentBoxMoveEnd(ctx: Context, globalCache: GlobalCache) {
  if (globalCache.commentBox?.movingId) {
    const {
      movingId,
      commentRC: { r, c },
      boxInitialPosition,
    } = globalCache.commentBox;
    globalCache.commentBox.movingId = undefined;
    const position = getCommentBoxPosition(movingId);
    if (
      position &&
      (position.left !== boxInitialPosition?.left ||
        position.top !== boxInitialPosition.top)
    ) {
      const { top, left } = position;
      const flowdata = getFlowdata(ctx);
      const cell = flowdata?.[r][c];
      if (!flowdata || !cell?.ps) return;
      cell.ps.left = left / ctx.zoomRatio;
      cell.ps.top = top / ctx.zoomRatio;
      setEditingComment(ctx, flowdata, r, c);
    }
  }
}
