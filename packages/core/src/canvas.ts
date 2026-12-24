import _ from "lodash";
import { defaultContext, getFlowdata } from "./context";
import { getRealCellValue, normalizedAttr } from "./modules/cell";
import {
  defaultFont,
  getCellTextInfo,
  getFontSet,
  getMeasureText,
} from "./modules/text";
import { isInlineStringCell } from "./modules/inline-string";
import {
  defaultFontFamily,
  HEADER_FONT_FAMILY,
  HEADER_FONT_SIZE,
} from "./modules/fonts";
import type { Cell } from "./types";
import { getSheetIndex, indexToColumnChar } from "./utils";
import { getBorderInfoComputeRange } from "./modules/border";
import {
  checkCF,
  drawCellPlaceholder,
  drawDataVerificationMarks,
  drawDropdownArrow,
  getCFCells,
  isShowFormulas,
} from "./modules";
import { cfTextCell, drawCFDecorations } from "./modules/cfDraw";
import { drawCornerMark } from "./modules/cellMarks";
import { cellHasValue } from "./modules/navigation";
import {
  CellDecoratorArgs,
  drawCellBackgroundDecorators,
  drawCellContentDecorators,
  drawCellForegroundDecorators,
  hasCellDecorators,
} from "./modules/extensions";
import {
  getCanvasTheme,
  resolveBorderColor,
  resolveCellFill,
  resolveCellTextColor,
} from "./theme";
import {
  fitCellToWidth,
  getCellFormatColor,
  shrinkCellToWidth,
} from "./modules/format";

export const defaultStyle = {
  fillStyle: "#000000",
  textBaseline: "middle",
  strokeStyle: "#dfdfdf",
  rowFillStyle: "#5e5e5e",
  textAlign: "center",
};

function isRealNum(val: any) {
  return !Number.isNaN(Number(val));
}

function getBorderFix() {
  return [-1, 0, 0, -1];
}

/**
 * Whether a single-line, unrotated text layout lies inside its cell's clip
 * rectangle (with a pixel of slack for glyph bearings), so drawing it without
 * clipping gives the same pixels.
 */
function textFitsCell(
  textInfo: any,
  cell: any,
  cellWidth: number,
  cellHeight: number
) {
  if (!textInfo || textInfo.type !== "plain" || textInfo.rotate) return false;
  // italic glyphs overhang their advance width
  if (cell?.it && cell.it !== "0") return false;
  const { values } = textInfo;
  if (!values || values.length !== 1) return false;
  const word = values[0];
  if (word.cancelLine || word.underLine || typeof word.content !== "string") {
    return false;
  }
  const asc = textInfo.asc ?? 0;
  const desc = textInfo.desc ?? 0;
  return (
    word.left >= 1 &&
    word.left + word.width <= cellWidth - 1 &&
    word.top - asc >= 0 &&
    word.top + desc <= cellHeight
  );
}

/**
 * Whether a text that is too long runs over the blank cells next to it: not
 * wrapped, clipped ("0") or shrunk text, nor numbers, booleans and errors.
 */
function textMayOverflow(cell: Cell) {
  if (
    cell.img ||
    (cell as any).sk ||
    (cell.tb != null && `${cell.tb}` !== "1")
  ) {
    return false;
  }
  const t = cell.ct?.t;
  return t !== "n" && t !== "d" && t !== "b" && t !== "e";
}

/** Whether the text of another cell may run over this one. */
function isBlankForText(cell: Cell | null | undefined) {
  return !cell || !(cellHasValue(cell) || cell.img || cell.mc);
}

/** Left/right indent (Format Cells > Alignment > Indent) in px. */
function cellIndent(cell: any, zoomRatio: number) {
  const ind = cell?.ind;
  if (!ind || cell.ht == null || `${cell.ht}` === "0") return 0;
  return ind * 9 * zoomRatio;
}

/**
 * The cell as it is laid out in a column `width` px wide: shrink-to-fit
 * text gets a smaller font, and numbers and dates that don't fit show fewer
 * decimals (General) or `####` (see fitCellToWidth). Everything else is
 * returned as is.
 */
function fitNumberCell(
  cell: any,
  width: number,
  renderCtx: CanvasRenderingContext2D,
  sheetCtx: any
) {
  if (!cell || (typeof cell.v !== "number" && !cell.sk)) return cell;
  const font = getFontSet(cell, sheetCtx.defaultFontSize, sheetCtx);
  const measure = (s: string) =>
    getMeasureText(s, renderCtx, sheetCtx, font).width;
  const avail = width - cellIndent(cell, sheetCtx.zoomRatio);
  const shrunk = shrinkCellToWidth(
    cell,
    avail,
    measure,
    sheetCtx.defaultFontSize
  );
  if (shrunk !== cell) return shrunk;
  return fitCellToWidth(cell, avail, measure);
}

type BorderPen = { width: number; dash: number[]; double?: boolean };

const THIN: BorderPen = { width: 1, dash: [] };

/** Border styles by number (0 is no border, unknown ones are thin). */
const BORDER_PENS: Record<string, BorderPen> = {
  "1": THIN,
  "2": { width: 1, dash: [1, 2] }, // hair
  "3": { width: 1, dash: [2] }, // dotted
  "4": { width: 1, dash: [3] }, // dashed
  "5": { width: 1, dash: [2, 5, 2] }, // dash dot
  "6": { width: 1, dash: [2, 2, 5, 2, 2] }, // dash dot dot
  "7": { width: 1, dash: [], double: true },
  "8": { width: 2, dash: [] }, // medium
  "9": { width: 2, dash: [3] }, // medium dashed
  "10": { width: 2, dash: [2, 5, 2] }, // medium dash dot
  "11": { width: 2, dash: [2, 2, 5, 2, 2] }, // medium dash dot dot
  "12": { width: 2, dash: [2, 5, 2] }, // slanted dash dot
  "13": { width: 3, dash: [] }, // thick
};

function strokeBorder(
  canvas: CanvasRenderingContext2D,
  style: unknown,
  color: string,
  horizontal: boolean,
  fromX: number,
  fromY: number,
  toX: number,
  toY: number
) {
  if (`${style}` === "0") return;
  const pen = BORDER_PENS[`${style}`] ?? THIN;
  canvas.save();
  canvas.setLineDash(pen.dash);
  canvas.lineWidth = pen.width;
  canvas.strokeStyle = color;
  canvas.beginPath();
  let shifts = [0];
  // a double line leaves its middle pixel free, a 2px line is pixel-aligned
  if (pen.double) shifts = [-1, 1];
  else if (pen.width === 2) shifts = [-0.5];
  shifts.forEach((shift) => {
    const dx = horizontal ? 0 : shift;
    const dy = horizontal ? shift : 0;
    canvas.moveTo(fromX + dx, fromY + dy);
    canvas.lineTo(toX + dx, toY + dy);
  });
  canvas.stroke();
  canvas.restore();
}

/**
 * Whether a floating object (chart, shape, picture, slicer) is selected:
 * the cell selection is not shown then.
 */
export function objectSelected(ctx: {
  activeChart?: string;
  selectedCharts?: string[];
  activeShapes?: string[];
  activeImg?: string;
  activeSlicer?: unknown;
}) {
  return !!(
    ctx.activeChart ||
    ctx.selectedCharts?.length ||
    ctx.activeShapes?.length ||
    ctx.activeImg ||
    ctx.activeSlicer
  );
}

export class Canvas {
  canvasElement: HTMLCanvasElement;

  sheetCtx: ReturnType<typeof defaultContext>;

  cellOverflowMapCache: any;

  /**
   * While drawMain runs without per-cell render hooks, default grid lines are
   * collected here (x1, y1, x2, y2 per segment) and stroked as one path after
   * all cells are filled, instead of one stroke() per cell edge.
   */
  gridLineBatch: number[] | null = null;

  /** Bottom (endY) of the last row drawn by the running drawMain. */
  gridLineBottomY = 0;

  /** Transform in effect for cell drawing (devicePixelRatio scale). */
  baseTransform: DOMMatrix | null = null;

  constructor(
    canvasElement: HTMLCanvasElement,
    ctx: ReturnType<typeof defaultContext>
  ) {
    this.canvasElement = canvasElement;
    this.sheetCtx = ctx;
    this.cellOverflowMapCache = {};
  }

  /**
   * Selection state of each row (`axis` "row") or column header: 0 none,
   * 1 part of the selection (Excel: tinted header, accent edge), 2 whole
   * row / column selected (stronger tint).
   */
  headerSelection(axis: "row" | "column"): (index: number) => 0 | 1 | 2 {
    const ranges = this.sheetCtx.luckysheet_select_save;
    if (!ranges || ranges.length === 0) return () => 0;
    // a selected chart / shape / picture: no cell selection shows (Excel)
    if (objectSelected(this.sheetCtx)) return () => 0;
    const acrossCount =
      axis === "row"
        ? this.sheetCtx.visibledatacolumn.length
        : this.sheetCtx.visibledatarow.length;
    const spans: [number, number, boolean][] = [];
    ranges.forEach((range) => {
      const along = axis === "row" ? range.row : range.column;
      const across = axis === "row" ? range.column : range.row;
      if (!along || !across || along[0] == null) return;
      const full =
        acrossCount > 0 &&
        Math.min(across[0], across[1] ?? across[0]) <= 0 &&
        Math.max(across[0], across[1] ?? across[0]) >= acrossCount - 1;
      const a = Math.min(along[0], along[1] ?? along[0]);
      const b = Math.max(along[0], along[1] ?? along[0]);
      spans.push([a, b, full]);
    });
    return (index: number) => {
      let state: 0 | 1 | 2 = 0;
      for (let i = 0; i < spans.length; i += 1) {
        const [a, b, full] = spans[i];
        if (index >= a && index <= b) {
          if (full) return 2;
          state = 1;
        }
      }
      return state;
    };
  }

  /** Header label font at the current zoom (drawn in a zoom-scaled space). */
  headerFont() {
    return `normal normal normal ${HEADER_FONT_SIZE}px ${HEADER_FONT_FAMILY}`;
  }

  drawRowHeader(scrollHeight: number, drawHeight?: number, offsetTop?: number) {
    if (_.isNil(drawHeight)) {
      [, drawHeight] = this.sheetCtx.luckysheetTableContentHW;
    }

    if (_.isNil(offsetTop)) {
      offsetTop = this.sheetCtx.columnHeaderHeight;
    }

    const renderCtx = this.canvasElement.getContext("2d");
    if (!renderCtx) return;

    const theme = getCanvasTheme(this.sheetCtx);
    const selected = this.headerSelection("row");
    const { rowHeaderWidth, zoomRatio } = this.sheetCtx;
    const rowhidden = this.sheetCtx.config?.rowhidden;

    renderCtx.save();
    renderCtx.scale(
      this.sheetCtx.devicePixelRatio,
      this.sheetCtx.devicePixelRatio
    );

    renderCtx.clearRect(0, offsetTop, rowHeaderWidth - 1, drawHeight);

    const headerFont = this.headerFont();
    renderCtx.font = headerFont;
    // @ts-ignore
    renderCtx.textBaseline = defaultStyle.textBaseline;
    renderCtx.fillStyle = defaultStyle.fillStyle;

    let dataset_row_st;
    let dataset_row_ed;
    dataset_row_st = _.sortedIndex(this.sheetCtx.visibledatarow, scrollHeight);
    dataset_row_ed = _.sortedIndex(
      this.sheetCtx.visibledatarow,
      scrollHeight + drawHeight
    );

    if (dataset_row_st === -1) {
      dataset_row_st = 0;
    }
    if (dataset_row_ed === -1) {
      dataset_row_ed = this.sheetCtx.visibledatarow.length - 1;
    }

    renderCtx.save();
    renderCtx.beginPath();
    // down to (not over) the frozen-pane line below a frozen part
    renderCtx.rect(0, offsetTop - 1, rowHeaderWidth - 1, drawHeight - 1);
    renderCtx.clip();

    let end_r;
    let start_r;
    const bodrder05 = 0.5; // Default 0.5
    let preEndR;
    // accent edges of selected rows, drawn over the separators
    const edges: [number, number][] = [];
    for (let r = dataset_row_st; r <= dataset_row_ed; r += 1) {
      if (r === 0) {
        start_r = -scrollHeight - 1;
      } else {
        start_r = this.sheetCtx.visibledatarow[r - 1] - scrollHeight - 1;
      }
      end_r = this.sheetCtx.visibledatarow[r] - scrollHeight;

      const firstOffset = dataset_row_st === r ? -2 : 0;
      const lastOffset = dataset_row_ed === r ? -2 : 0;

      if (
        this.sheetCtx.hooks.beforeRenderRowHeaderCell?.(
          `${r + 1}`,
          r,
          start_r + offsetTop + firstOffset,
          rowHeaderWidth - 1,
          end_r - start_r + 1 + lastOffset - firstOffset,
          renderCtx
        ) === false
      ) {
        continue;
      }

      if (rowhidden?.[r] == null) {
        const state = selected(r);
        renderCtx.fillStyle =
          state === 2
            ? theme.headerFullBackground
            : state === 1
              ? theme.headerSelectedBackground
              : theme.headerBackground;
        renderCtx.fillRect(
          0,
          start_r + offsetTop + firstOffset,
          rowHeaderWidth - 1,
          end_r - start_r + 1 + lastOffset - firstOffset
        );
        if (state) edges.push([start_r + offsetTop - 1, end_r - start_r]);
        renderCtx.fillStyle =
          state === 2
            ? theme.headerFullText
            : state === 1
              ? theme.headerSelectedText
              : theme.headerText;

        renderCtx.save(); // save scale before draw text
        renderCtx.scale(zoomRatio, zoomRatio);
        const textMetrics = getMeasureText(
          r + 1,
          renderCtx,
          this.sheetCtx,
          headerFont
        );
        const horizonAlignPos = Math.round(
          (rowHeaderWidth - 2 - textMetrics.width * zoomRatio) / 2
        );
        const verticalAlignPos = Math.round(
          start_r + (end_r - start_r) / 2 + offsetTop
        );

        renderCtx.fillText(
          `${r + 1}`,
          horizonAlignPos / zoomRatio,
          verticalAlignPos / zoomRatio
        );
        renderCtx.restore(); // restore scale after draw text
      }

      renderCtx.lineWidth = 1;
      renderCtx.strokeStyle = theme.headerLine;

      // vertical: the header's edge towards the cells
      renderCtx.beginPath();
      renderCtx.moveTo(rowHeaderWidth - 2 + bodrder05, start_r + offsetTop - 2);
      renderCtx.lineTo(rowHeaderWidth - 2 + bodrder05, end_r + offsetTop - 2);
      renderCtx.stroke();

      if (rowhidden && rowhidden[r] == null && rowhidden[r + 1] != null) {
        renderCtx.beginPath();
        renderCtx.moveTo(-1, end_r + offsetTop - 4 + bodrder05);
        renderCtx.lineTo(rowHeaderWidth - 1, end_r + offsetTop - 4 + bodrder05);
        renderCtx.stroke();
      } else if (rowhidden == null || rowhidden[r] == null) {
        renderCtx.beginPath();
        renderCtx.moveTo(-1, end_r + offsetTop - 2 + bodrder05);
        renderCtx.lineTo(rowHeaderWidth - 1, end_r + offsetTop - 2 + bodrder05);
        renderCtx.stroke();
      }

      if (rowhidden?.[r - 1] != null && preEndR !== undefined) {
        renderCtx.beginPath();
        renderCtx.moveTo(-1, preEndR + offsetTop + bodrder05);
        renderCtx.lineTo(rowHeaderWidth - 1, preEndR + offsetTop + bodrder05);
        renderCtx.stroke();
      }

      preEndR = end_r;

      this.sheetCtx.hooks.afterRenderRowHeaderCell?.(
        `${r + 1}`,
        r,
        start_r + offsetTop + firstOffset,
        rowHeaderWidth - 1,
        end_r - start_r + 1 + lastOffset - firstOffset,
        renderCtx
      );
    }

    // 2px accent edge on the side facing the cells, over the separators
    // (none when the headers are hidden: it would bleed onto the first column)
    if (edges.length > 0 && rowHeaderWidth > 3) {
      renderCtx.fillStyle = theme.accent;
      edges.forEach(([y, h]) => {
        renderCtx.fillRect(rowHeaderWidth - 3, y, 2, h);
      });
    }

    // Must be restored twice, otherwise it will be enlarged under window.devicePixelRatio = 1.5
    renderCtx.restore();
    renderCtx.restore();
  }

  drawColumnHeader(
    scrollWidth: number,
    drawWidth?: number,
    offsetLeft?: number
  ) {
    if (drawWidth === undefined) {
      [drawWidth] = this.sheetCtx.luckysheetTableContentHW;
    }

    if (offsetLeft === undefined) {
      offsetLeft = this.sheetCtx.rowHeaderWidth;
    }

    const renderCtx = this.canvasElement.getContext("2d");
    if (!renderCtx) return;

    const theme = getCanvasTheme(this.sheetCtx);
    const selected = this.headerSelection("column");
    const { columnHeaderHeight, zoomRatio } = this.sheetCtx;
    const colhidden = this.sheetCtx.config?.colhidden;

    renderCtx.save();
    renderCtx.scale(
      this.sheetCtx.devicePixelRatio,
      this.sheetCtx.devicePixelRatio
    );
    renderCtx.clearRect(offsetLeft, 0, drawWidth, columnHeaderHeight - 1);

    const headerFont = this.headerFont();
    renderCtx.font = headerFont;
    // @ts-ignore
    renderCtx.textBaseline = defaultStyle.textBaseline;
    renderCtx.fillStyle = defaultStyle.fillStyle;

    let dataset_col_st;
    let dataset_col_ed;
    dataset_col_st = _.sortedIndex(
      this.sheetCtx.visibledatacolumn,
      scrollWidth
    );
    dataset_col_ed = _.sortedIndex(
      this.sheetCtx.visibledatacolumn,
      scrollWidth + drawWidth
    );

    if (dataset_col_st === -1) {
      dataset_col_st = 0;
    }
    if (dataset_col_ed === -1) {
      dataset_col_ed = this.sheetCtx.visibledatacolumn.length - 1;
    }

    renderCtx.save();
    renderCtx.beginPath();
    renderCtx.rect(offsetLeft - 1, 0, drawWidth, columnHeaderHeight - 1);
    renderCtx.clip();

    let end_c;
    let start_c;
    const bodrder05 = 0.5; // Default 0.5
    let preEndC;
    // accent edges of selected columns, drawn over the separators
    const edges: [number, number][] = [];
    for (let c = dataset_col_st; c <= dataset_col_ed; c += 1) {
      if (c === 0) {
        start_c = -scrollWidth;
      } else {
        start_c = this.sheetCtx.visibledatacolumn[c - 1] - scrollWidth;
      }
      end_c = this.sheetCtx.visibledatacolumn[c] - scrollWidth;

      const abc = indexToColumnChar(c);

      if (
        this.sheetCtx.hooks.beforeRenderColumnHeaderCell?.(
          abc,
          c,
          start_c + offsetLeft - 1,
          end_c - start_c,
          columnHeaderHeight - 1,
          renderCtx
        ) === false
      ) {
        continue;
      }

      if (colhidden?.[c] == null) {
        const state = selected(c);
        renderCtx.fillStyle =
          state === 2
            ? theme.headerFullBackground
            : state === 1
              ? theme.headerSelectedBackground
              : theme.headerBackground;
        renderCtx.fillRect(
          start_c + offsetLeft - 1,
          0,
          end_c - start_c,
          columnHeaderHeight - 1
        );
        if (state) edges.push([start_c + offsetLeft - 2, end_c - start_c + 1]);
        renderCtx.fillStyle =
          state === 2
            ? theme.headerFullText
            : state === 1
              ? theme.headerSelectedText
              : theme.headerText;

        renderCtx.save(); // save scale before draw text
        renderCtx.scale(zoomRatio, zoomRatio);

        const textMetrics = getMeasureText(
          abc,
          renderCtx,
          this.sheetCtx,
          headerFont
        );

        const horizonAlignPos = Math.round(
          start_c +
            (end_c - start_c) / 2 +
            offsetLeft -
            1 -
            (textMetrics.width * zoomRatio) / 2
        );
        const verticalAlignPos = Math.round((columnHeaderHeight - 1) / 2);

        renderCtx.fillText(
          abc,
          horizonAlignPos / zoomRatio,
          verticalAlignPos / zoomRatio
        );
        renderCtx.restore(); // restore scale after draw text
      }

      renderCtx.lineWidth = 1;
      renderCtx.strokeStyle = theme.headerLine;

      if (colhidden && colhidden[c] == null && colhidden[c + 1] != null) {
        renderCtx.beginPath();
        renderCtx.moveTo(end_c + offsetLeft - 4 + bodrder05, 0);
        renderCtx.lineTo(
          end_c + offsetLeft - 4 + bodrder05,
          columnHeaderHeight - 2
        );
        renderCtx.stroke();
      } else if (colhidden == null || colhidden[c] == null) {
        renderCtx.beginPath();
        renderCtx.moveTo(end_c + offsetLeft - 2 + bodrder05, 0);
        renderCtx.lineTo(
          end_c + offsetLeft - 2 + bodrder05,
          columnHeaderHeight - 2
        );
        renderCtx.stroke();
      }

      if (colhidden?.[c - 1] != null && preEndC !== undefined) {
        renderCtx.beginPath();
        renderCtx.moveTo(preEndC + offsetLeft + bodrder05, 0);
        renderCtx.lineTo(
          preEndC + offsetLeft + bodrder05,
          columnHeaderHeight - 2
        );
        renderCtx.stroke();
      }

      // horizen: the header's edge towards the cells
      renderCtx.beginPath();
      renderCtx.moveTo(
        start_c + offsetLeft - 1,
        columnHeaderHeight - 2 + bodrder05
      );
      renderCtx.lineTo(
        end_c + offsetLeft - 1,
        columnHeaderHeight - 2 + bodrder05
      );
      renderCtx.stroke();

      preEndC = end_c;

      this.sheetCtx.hooks.afterRenderColumnHeaderCell?.(
        abc,
        c,
        start_c + offsetLeft - 1,
        end_c - start_c,
        columnHeaderHeight - 1,
        renderCtx
      );
    }

    // 2px accent edge on the side facing the cells, over the separators
    // (none when the headers are hidden: it would bleed onto the first row)
    if (edges.length > 0 && columnHeaderHeight > 3) {
      renderCtx.fillStyle = theme.accent;
      edges.forEach(([x, w]) => {
        renderCtx.fillRect(x, columnHeaderHeight - 3, w, 2);
      });
    }

    // Must be restored twice, otherwise it will be enlarged under window.devicePixelRatio = 1.5
    renderCtx.restore();
    renderCtx.restore();
  }

  drawMain({
    scrollWidth,
    scrollHeight,
    drawWidth,
    drawHeight,
    offsetLeft,
    offsetTop,
    columnOffsetCell,
    rowOffsetCell,
    clear,
  }: {
    scrollWidth: number;
    scrollHeight: number;
    drawWidth?: number;
    drawHeight?: number;
    offsetLeft?: number;
    offsetTop?: number;
    columnOffsetCell?: number;
    rowOffsetCell?: number;
    clear?: boolean;
  }) {
    const flowdata = getFlowdata(this.sheetCtx);
    if (_.isNil(flowdata)) {
      return;
    }

    if (drawWidth === undefined) {
      [drawWidth] = this.sheetCtx.luckysheetTableContentHW;
    }
    if (drawHeight === undefined) {
      [, drawHeight] = this.sheetCtx.luckysheetTableContentHW;
    }

    if (offsetLeft === undefined) {
      offsetLeft = this.sheetCtx.rowHeaderWidth;
    }
    if (offsetTop === undefined) {
      offsetTop = this.sheetCtx.columnHeaderHeight;
    }

    if (columnOffsetCell === undefined) {
      columnOffsetCell = 0;
    }
    if (rowOffsetCell === undefined) {
      rowOffsetCell = 0;
    }

    // let renderCtx = null;
    // if (_.isNil(mycanvas)) {
    //   renderCtx = $("#renderCtx")
    //     .get(0)
    //     .getContext("2d");
    // } else {
    //   if (getObjType(mycanvas) === "object") {
    //     try {
    //       renderCtx = mycanvas.get(0).getContext("2d");
    //     } catch (err) {
    //       renderCtx = mycanvas;
    //     }
    //   } else {
    //     renderCtx = $("#" + mycanvas)
    //       .get(0)
    //       .getContext("2d");
    //   }
    // }
    const renderCtx = this.canvasElement.getContext("2d");
    if (!renderCtx) return;

    renderCtx.save();
    renderCtx.scale(
      this.sheetCtx.devicePixelRatio,
      this.sheetCtx.devicePixelRatio
    );
    if (clear) {
      renderCtx.clearRect(
        0,
        0,
        this.sheetCtx.luckysheetTableContentHW[0],
        this.sheetCtx.luckysheetTableContentHW[1]
      );
    }

    let rowStart: number;
    let rowEnd: number;
    let colStart: number;
    let colEnd: number;

    rowStart = _.sortedIndex(this.sheetCtx.visibledatarow, scrollHeight);
    rowEnd = _.sortedIndex(
      this.sheetCtx.visibledatarow,
      scrollHeight + drawHeight
    );

    if (rowStart === -1) {
      rowStart = 0;
    }

    rowStart += rowOffsetCell;

    if (rowEnd === -1) {
      rowEnd = this.sheetCtx.visibledatarow.length - 1;
    }

    rowEnd += rowOffsetCell;

    if (rowEnd >= this.sheetCtx.visibledatarow.length) {
      rowEnd = this.sheetCtx.visibledatarow.length - 1;
    }

    colStart = _.sortedIndex(this.sheetCtx.visibledatacolumn, scrollWidth);
    colEnd = _.sortedIndex(
      this.sheetCtx.visibledatacolumn,
      scrollWidth + drawWidth
    );

    if (colStart === -1) {
      colStart = 0;
    }

    colStart += columnOffsetCell;

    if (colEnd === -1) {
      colEnd = this.sheetCtx.visibledatacolumn.length - 1;
    }

    colEnd += columnOffsetCell;

    if (colEnd >= this.sheetCtx.visibledatacolumn.length) {
      colEnd = this.sheetCtx.visibledatacolumn.length - 1;
    }

    const rowEndY = this.sheetCtx.visibledatarow[rowEnd];
    const colEndX = this.sheetCtx.visibledatacolumn[colEnd];

    renderCtx.fillStyle = getCanvasTheme(this.sheetCtx).cellBackground;
    renderCtx.fillRect(
      offsetLeft - 1,
      offsetTop - 1,
      colEndX - scrollWidth,
      rowEndY - scrollHeight
    );
    renderCtx.font = defaultFont(
      this.sheetCtx.defaultFontSize,
      defaultFontFamily(this.sheetCtx)
    );
    renderCtx.fillStyle = defaultStyle.fillStyle;

    const cellupdate: {
      r: number;
      c: number;
      startX: number;
      startY: number;
      endY: number;
      endX: number;
      firstcolumnlen: number;
    }[] = [];
    const mergeCache: any = {};
    const borderOffset: any = {};

    const bodrder05 = 0.5; // Default 0.5

    this.sheetCtx.hooks.beforeRenderCellArea?.(flowdata, renderCtx);

    // Batching reorders grid lines after cell fills. That is pixel-identical
    // only when lines are pixel-aligned (anti-aliased edges at fractional
    // zoom / devicePixelRatio blend differently), and per-cell hooks may draw
    // over cell edges, so keep the interleaved order otherwise.
    this.gridLineBatch =
      this.sheetCtx.zoomRatio === 1 &&
      Number.isInteger(this.sheetCtx.devicePixelRatio) &&
      !this.sheetCtx.hooks.beforeRenderCell &&
      !this.sheetCtx.hooks.afterRenderCell
        ? []
        : null;
    this.gridLineBottomY = rowEndY - scrollHeight;
    this.baseTransform =
      typeof renderCtx.getTransform === "function"
        ? renderCtx.getTransform()
        : null;
    const hasBorders =
      (this.sheetCtx.config?.borderInfo?.length ?? 0) > 0 ||
      !!this.sheetCtx.config?.sourceBorders;

    for (let r = rowStart; r <= rowEnd; r += 1) {
      let startY;
      if (r === 0) {
        startY = -scrollHeight - 1;
      } else {
        startY = this.sheetCtx.visibledatarow[r - 1] - scrollHeight - 1;
      }

      const endY = this.sheetCtx.visibledatarow[r] - scrollHeight;

      if (this.sheetCtx.config?.rowhidden?.[r] != null) {
        continue;
      }

      for (let c = colStart; c <= colEnd; c += 1) {
        let startX;
        if (c === 0) {
          startX = -scrollWidth;
        } else {
          startX = this.sheetCtx.visibledatacolumn[c - 1] - scrollWidth;
        }

        const endX = this.sheetCtx.visibledatacolumn[c] - scrollWidth;

        if (this.sheetCtx.config?.colhidden?.[c] != null) {
          continue;
        }

        let firstcolumnlen = this.sheetCtx.defaultcollen;
        if (this.sheetCtx.config?.columnlen?.[c]) {
          firstcolumnlen = this.sheetCtx.config.columnlen[c];
        }

        if (flowdata?.[r]?.[c]) {
          const value = flowdata[r][c];

          if (value?.mc) {
            if (hasBorders) {
              borderOffset[`${r}_${c}`] = {
                startY,
                startX,
                endY,
                endX,
              };
            }

            if ("rs" in value.mc) {
              const key = `r${r}c${c}`;
              mergeCache[key] = cellupdate.length;
            } else {
              const key = `r${value.mc.r}c${value.mc.c}`;
              const margeMain = cellupdate[mergeCache[key]];

              if (_.isNil(margeMain)) {
                mergeCache[key] = cellupdate.length;
                cellupdate.push({
                  r,
                  c,
                  startX,
                  startY,
                  endY,
                  endX,
                  firstcolumnlen,
                });
              } else {
                if (margeMain.c === c) {
                  margeMain.endY += endY - startY - 1;
                }

                if (margeMain.r === r) {
                  margeMain.endX += endX - startX;
                  margeMain.firstcolumnlen += firstcolumnlen;
                }
              }

              continue;
            }
          }
        }

        cellupdate.push({
          r,
          c,
          startY,
          startX,
          endY,
          endX,
          firstcolumnlen,
        });
        if (hasBorders) {
          borderOffset[`${r}_${c}`] = {
            startY,
            startX,
            endY,
            endX,
          };
        }
      }
    }

    // const dynamicArrayCompute = dynamicArrayCompute(
    //   this.sheetCtx.luckysheetfile[
    //     getSheetIndex(this.sheetCtx.currentSheetId)
    //   ].dynamicArray
    // );
    const dynamicArrayCompute: any = {};

    // const afCompute = alternateformat.getComputeMap();
    const afCompute: any = {};

    // const cfCompute = conditionformat.getComputeMap();
    const cfCompute: any = getCFCells(this.sheetCtx, cellupdate);

    const cellOverflowMap = this.getCellOverflowMap(
      renderCtx,
      colStart,
      colEnd,
      rowStart,
      rowEnd
    );

    const mcArr: { r: number; c: number }[] = [];

    for (let cud = 0; cud < cellupdate.length; cud += 1) {
      const item = cellupdate[cud];
      const { r } = item;
      const { c } = item;
      const { startY } = item;
      const { startX } = item;
      const { endY } = item;
      const { endX } = item;

      if (_.isNil(flowdata[r])) {
        continue;
      }

      if (_.isNil(flowdata[r][c])) {
        this.nullCellRender(
          r,
          c,
          startY,
          startX,
          endY,
          endX,
          renderCtx,
          afCompute,
          cfCompute,
          offsetLeft,
          offsetTop,
          dynamicArrayCompute,
          cellOverflowMap,
          colStart,
          colEnd,
          scrollHeight,
          scrollWidth,
          bodrder05
        );
      } else {
        const cell = flowdata[r][c];
        let value = null;

        if (cell?.mc) {
          mcArr.push(cellupdate[cud]);
          // continue;
        } else {
          value = getRealCellValue(r, c, flowdata);
        }

        if (_.isNil(value) || value.toString().length === 0) {
          this.nullCellRender(
            r,
            c,
            startY,
            startX,
            endY,
            endX,
            renderCtx,
            afCompute,
            cfCompute,
            offsetLeft,
            offsetTop,
            dynamicArrayCompute,
            cellOverflowMap,
            colStart,
            colEnd,
            scrollHeight,
            scrollWidth,
            bodrder05
          );

          // const borderfix = getBorderFix(flowdata, r, c);
          // const cellsize = [
          //   startX + offsetLeft + borderfix[0],
          //   startY + offsetTop + borderfix[1],
          //   endX - startX - 3 + borderfix[2],
          //   endY - startY - 3 - 1 + borderfix[3],
          // ];
          // this.sparklinesRender(
          //   r,
          //   c,
          //   cellsize[0],
          //   cellsize[1],
          //   "renderCtx",
          //   renderCtx
          // );
        } else {
          if (`${r}_${c}` in dynamicArrayCompute) {
            value = dynamicArrayCompute[`${r}_${c}`].v;
          }

          this.cellRender(
            r,
            c,
            startY,
            startX,
            endY,
            endX,
            value,
            renderCtx,
            afCompute,
            cfCompute,
            offsetLeft,
            offsetTop,
            dynamicArrayCompute,
            cellOverflowMap,
            colStart,
            colEnd,
            scrollHeight,
            scrollWidth,
            bodrder05
          );
        }
      }
    }

    // XLSX/native snapshots may only store the merge anchor, with null
    // followers. Keep a merge whenever its rectangle intersects this draw
    // area, even if its anchor row/column has scrolled out of view.
    const drawnMerges = new Set(
      mcArr.map(({ r, c }) => {
        const mc = flowdata[r]?.[c]?.mc;
        return `${mc?.r}_${mc?.c}`;
      })
    );
    for (const merge of Object.values(this.sheetCtx.config?.merge ?? {})) {
      const { r, c, rs, cs } = merge;
      if (
        r > rowEnd ||
        r + rs - 1 < rowStart ||
        c > colEnd ||
        c + cs - 1 < colStart ||
        drawnMerges.has(`${r}_${c}`) ||
        !flowdata[r]?.[c]?.mc
      )
        continue;
      mcArr.push({ r, c });
    }

    for (let m = 0; m < mcArr.length; m += 1) {
      const item = mcArr[m];
      let { r } = item;
      let { c } = item;
      let startY: number;
      let startX: number;

      const cell = flowdata[r][c];
      if (!cell) continue;

      let value = null;

      const mergeMaindata = cell.mc;
      if (!mergeMaindata) continue;

      value = getRealCellValue(mergeMaindata.r, mergeMaindata.c, flowdata);

      r = mergeMaindata.r;
      c = mergeMaindata.c;

      const mainCell = flowdata[r][c];

      if (!mainCell?.mc?.rs || !mainCell.mc?.cs) {
        continue;
      }

      if (c === 0) {
        startX = -scrollWidth;
      } else {
        startX = this.sheetCtx.visibledatacolumn[c - 1] - scrollWidth;
      }

      if (r === 0) {
        startY = -scrollHeight - 1;
      } else {
        startY = this.sheetCtx.visibledatarow[r - 1] - scrollHeight - 1;
      }

      const endY =
        this.sheetCtx.visibledatarow[r + mainCell.mc.rs - 1] - scrollHeight;
      const endX =
        this.sheetCtx.visibledatacolumn[c + mainCell.mc.cs - 1] - scrollWidth;

      if (_.isNil(value) || value.toString().length === 0) {
        this.nullCellRender(
          r,
          c,
          startY,
          startX,
          endY,
          endX,
          renderCtx,
          afCompute,
          cfCompute,
          offsetLeft,
          offsetTop,
          dynamicArrayCompute,
          cellOverflowMap,
          colStart,
          colEnd,
          scrollHeight,
          scrollWidth,
          bodrder05,
          true
        );

        // const borderfix = getBorderFix(flowdata, r, c);
        // const cellsize = [
        //   startX + offsetLeft + borderfix[0],
        //   startY + offsetTop + borderfix[1],
        //   endX - startX - 3 + borderfix[2],
        //   endY - startY - 3 - 1 + borderfix[3],
        // ];
        // this.sparklinesRender(
        //   r,
        //   c,
        //   cellsize[0],
        //   cellsize[1],
        //   "renderCtx",
        //   renderCtx
        // );
      } else {
        if (`${r}_${c}` in dynamicArrayCompute) {
          value = dynamicArrayCompute[`${r}_${c}`].v;
        }
        this.cellRender(
          r,
          c,
          startY,
          startX,
          endY,
          endX,
          value,
          renderCtx,
          afCompute,
          cfCompute,
          offsetLeft,
          offsetTop,
          dynamicArrayCompute,
          cellOverflowMap,
          colStart,
          colEnd,
          scrollHeight,
          scrollWidth,
          bodrder05,
          true
        );
      }
    }

    // default grid lines go under explicit cell borders
    this.flushGridLines(renderCtx);

    if (hasBorders) {
      type BorderRender = (
        style: any,
        color: string,
        startY: number,
        startX: number,
        endY: number,
        endX: number,
        _offsetLeft: number,
        _offsetTop: number,
        canvas: CanvasRenderingContext2D
      ) => void;

      const borderSlashRender: BorderRender = (
        style,
        color,
        startY,
        startX,
        endY,
        endX,
        _offsetLeft,
        _offsetTop,
        canvas
      ) => {
        const moveX = startX - 2 + bodrder05 + _offsetLeft;
        const moveY = startY + _offsetTop;
        const toX = endX - 2 + bodrder05 + _offsetLeft;
        const toY = endY - 2 + bodrder05 + _offsetTop;
        strokeBorder(
          canvas,
          style,
          resolveBorderColor(this.sheetCtx, color),
          false,
          moveX,
          moveY,
          toX,
          toY
        );
      };

      const borderLeftRender: BorderRender = (
        style,
        color,
        startY,
        startX,
        endY,
        endX,
        _offsetLeft,
        _offsetTop,
        canvas
      ) => {
        const moveX = startX - 2 + bodrder05 + _offsetLeft;
        const moveY = startY + _offsetTop - 1;
        const toX = startX - 2 + bodrder05 + _offsetLeft;
        const toY = endY - 2 + bodrder05 + _offsetTop;
        strokeBorder(
          canvas,
          style,
          resolveBorderColor(this.sheetCtx, color),
          false,
          moveX,
          moveY,
          toX,
          toY
        );
      };

      const borderRightRender: BorderRender = (
        style,
        color,
        startY,
        startX,
        endY,
        endX,
        _offsetLeft,
        _offsetTop,
        canvas
      ) => {
        const moveX = endX - 2 + bodrder05 + _offsetLeft;
        const moveY = startY + _offsetTop - 1;
        const toX = endX - 2 + bodrder05 + _offsetLeft;
        const toY = endY - 2 + bodrder05 + _offsetTop;
        strokeBorder(
          canvas,
          style,
          resolveBorderColor(this.sheetCtx, color),
          false,
          moveX,
          moveY,
          toX,
          toY
        );
      };

      const borderBottomRender: BorderRender = (
        style,
        color,
        startY,
        startX,
        endY,
        endX,
        _offsetLeft,
        _offsetTop,
        canvas
      ) => {
        const moveX = startX - 2 + bodrder05 + _offsetLeft;
        const moveY = endY - 2 + bodrder05 + _offsetTop;
        const toX = endX - 2 + bodrder05 + _offsetLeft;
        const toY = endY - 2 + bodrder05 + _offsetTop;
        strokeBorder(
          canvas,
          style,
          resolveBorderColor(this.sheetCtx, color),
          true,
          moveX,
          moveY,
          toX,
          toY
        );
      };

      const borderTopRender: BorderRender = (
        style,
        color,
        startY,
        startX,
        endY,
        endX,
        _offsetLeft,
        _offsetTop,
        canvas
      ) => {
        const moveX = startX - 2 + bodrder05 + _offsetLeft;
        const moveY = startY - 1 + bodrder05 + _offsetTop;
        const toX = endX - 2 + bodrder05 + _offsetLeft;
        const toY = startY - 1 + bodrder05 + _offsetTop;
        strokeBorder(
          canvas,
          style,
          resolveBorderColor(this.sheetCtx, color),
          true,
          moveX,
          moveY,
          toX,
          toY
        );
      };

      const borderInfoCompute = getBorderInfoComputeRange(
        this.sheetCtx,
        rowStart,
        rowEnd,
        colStart,
        colEnd
      );

      Object.keys(borderInfoCompute).forEach((x) => {
        const bdRow = Number(x.substring(0, x.indexOf("_")));
        const bdCol = Number(x.substring(x.indexOf("_") + 1));

        if (borderOffset[`${bdRow}_${bdCol}`]) {
          const { startY } = borderOffset[`${bdRow}_${bdCol}`];
          const { startX } = borderOffset[`${bdRow}_${bdCol}`];
          const { endY } = borderOffset[`${bdRow}_${bdCol}`];
          const { endX } = borderOffset[`${bdRow}_${bdCol}`];

          const cellOverflow_colInObj = this.cellOverflow_colIn(
            cellOverflowMap,
            bdRow,
            bdCol,
            colStart,
            colEnd
          );

          for (const diagonal of ["s", "u"] as const) {
            const borderSlash = borderInfoCompute[x][diagonal];
            if (
              !borderSlash ||
              (cellOverflow_colInObj.colIn &&
                cellOverflow_colInObj.stc !== bdCol)
            )
              continue;
            // a merged area has one diagonal, also when it is partly visible
            const { merge } = borderSlash;
            const rows = this.sheetCtx.visibledatarow;
            const cols = this.sheetCtx.visibledatacolumn;
            const top = merge
              ? (rows[merge.r - 1] ?? 0) - scrollHeight - 1
              : startY;
            const bottom = merge
              ? rows[merge.r + merge.rs - 1] - scrollHeight
              : endY;
            borderSlashRender(
              borderSlash.style,
              borderSlash.color,
              diagonal === "s" ? top : bottom,
              merge ? (cols[merge.c - 1] ?? 0) - scrollWidth : startX,
              diagonal === "s" ? bottom : top,
              merge ? cols[merge.c + merge.cs - 1] - scrollWidth : endX,
              offsetLeft!,
              offsetTop!,
              renderCtx
            );
          }

          const borderLeft = borderInfoCompute[x].l;
          if (
            borderLeft &&
            (!cellOverflow_colInObj.colIn ||
              cellOverflow_colInObj.stc === bdCol)
          ) {
            borderLeftRender(
              borderLeft.style,
              borderLeft.color,
              startY,
              startX,
              endY,
              endX,
              offsetLeft!,
              offsetTop!,
              renderCtx
            );
          }

          const borderRight = borderInfoCompute[x].r;
          if (
            borderRight &&
            (!cellOverflow_colInObj.colIn || cellOverflow_colInObj.colLast)
          ) {
            borderRightRender(
              borderRight.style,
              borderRight.color,
              startY,
              startX,
              endY,
              endX,
              offsetLeft!,
              offsetTop!,
              renderCtx
            );
          }

          const borderTop = borderInfoCompute[x].t;
          if (borderTop) {
            borderTopRender(
              borderTop.style,
              borderTop.color,
              startY,
              startX,
              endY,
              endX,
              offsetLeft!,
              offsetTop!,
              renderCtx
            );
          }

          const borderBottom = borderInfoCompute[x].b;
          if (borderBottom) {
            borderBottomRender(
              borderBottom.style,
              borderBottom.color,
              startY,
              startX,
              endY,
              endX,
              offsetLeft!,
              offsetTop!,
              renderCtx
            );
          }
        }
      });
    }

    // Clear the gutter after the final column so cell contents cannot overflow into it.
    if (colEnd === this.sheetCtx.visibledatacolumn.length - 1) {
      renderCtx.clearRect(
        colEndX - scrollWidth + offsetLeft - 1,
        offsetTop - 1,
        this.sheetCtx.ch_width - this.sheetCtx.visibledatacolumn[colEnd],
        rowEndY - scrollHeight
      );
    }

    renderCtx.restore();
    this.baseTransform = null;
  }

  /** Default grid line segment: batched during drawMain, else stroked now. */
  gridLine(
    renderCtx: CanvasRenderingContext2D,
    x1: number,
    y1: number,
    x2: number,
    y2: number
  ) {
    if (this.gridLineBatch) {
      this.gridLineBatch.push(x1, y1, x2, y2);
      return;
    }
    renderCtx.beginPath();
    renderCtx.moveTo(x1, y1);
    renderCtx.lineTo(x2, y2);
    renderCtx.lineWidth = 1;
    renderCtx.strokeStyle = getCanvasTheme(this.sheetCtx).gridLine;
    renderCtx.stroke();
    renderCtx.closePath();
  }

  /**
   * A cell's right grid line reaches 1px into the row below, where that
   * row's fill used to paint over it. Batched lines are stroked after all
   * fills, so they stop short instead, unless no row is drawn below.
   */
  gridLineTrim(endY: number) {
    return this.gridLineBatch && endY < this.gridLineBottomY ? 1 : 0;
  }

  flushGridLines(renderCtx: CanvasRenderingContext2D) {
    const lines = this.gridLineBatch;
    this.gridLineBatch = null;
    if (!lines || lines.length === 0) return;
    renderCtx.beginPath();
    for (let i = 0; i < lines.length; i += 4) {
      renderCtx.moveTo(lines[i], lines[i + 1]);
      renderCtx.lineTo(lines[i + 2], lines[i + 3]);
    }
    renderCtx.lineWidth = 1;
    renderCtx.strokeStyle = getCanvasTheme(this.sheetCtx).gridLine;
    renderCtx.stroke();
  }

  getCellOverflowMap(
    canvas: CanvasRenderingContext2D,
    colStart: number,
    colEnd: number,
    rowStart: number,
    rowEnd: number
  ) {
    const flowdata = getFlowdata(this.sheetCtx);
    const map: any = {};
    const data = flowdata;
    // Show Formulas draws every cell in its own column
    if (!data || isShowFormulas(this.sheetCtx)) {
      return map;
    }
    const index = getSheetIndex(this.sheetCtx, this.sheetCtx.currentSheetId);
    const rules =
      index == null
        ? undefined
        : this.sheetCtx.luckysheetfile[index].dataVerification;

    for (let r = rowStart; r <= rowEnd; r += 1) {
      if (this.sheetCtx.config?.rowhidden?.[r] != null) continue;
      if (_.isNil(data[r])) {
        continue;
      }

      if (this.cellOverflowMapCache[r]) {
        map[r] = this.cellOverflowMapCache[r];
        continue;
      }

      let hasCellOver = false;

      for (let c = 0; c < data[r].length; c += 1) {
        const cell = data[r][c];

        if (!cell || !textMayOverflow(cell)) continue;
        if (rules?.[`${r}_${c}`]?.type === "checkbox") continue;

        if (this.sheetCtx.config?.colhidden?.[c] != null) {
          continue;
        }

        if (
          (!_.isEmpty(cell.v) || isInlineStringCell(cell)) &&
          _.isNil(cell.mc)
        ) {
          const horizonAlign = normalizedAttr(data, r, c, "ht");
          const blocked = (n: number) =>
            n < 0 || n >= data[r].length || !isBlankForText(data[r][n]);
          // most texts have neighbours: those need no measuring
          if (
            (horizonAlign === "2" || blocked(c + 1)) &&
            (horizonAlign === "1" || blocked(c - 1))
          ) {
            continue;
          }

          const textMetricsObj = getCellTextInfo(cell, canvas, this.sheetCtx, {
            r,
            c,
          });
          let textMetrics = 0;
          if (textMetricsObj) {
            textMetrics =
              textMetricsObj.textWidthAll +
              cellIndent(cell, this.sheetCtx.zoomRatio);
          }

          // canvas.measureText(value).width;

          const startX = c - 1 < 0 ? 0 : this.sheetCtx.visibledatacolumn[c - 1];
          const endX = this.sheetCtx.visibledatacolumn[c];

          let stc;
          let edc;

          if (endX - startX < textMetrics) {
            if (horizonAlign === "0") {
              const trace_forward = this.cellOverflow_trace(
                r,
                c,
                c - 1,
                "forward",
                horizonAlign,
                textMetrics
              );
              const trace_backward = this.cellOverflow_trace(
                r,
                c,
                c + 1,
                "backward",
                horizonAlign,
                textMetrics
              );

              if (trace_forward.success) {
                stc = trace_forward.c;
              } else {
                stc = trace_forward.c + 1;
              }

              if (trace_backward.success) {
                edc = trace_backward.c;
              } else {
                edc = trace_backward.c - 1;
              }
            } else if (horizonAlign === "1") {
              const trace = this.cellOverflow_trace(
                r,
                c,
                c + 1,
                "backward",
                horizonAlign,
                textMetrics
              );
              stc = c;

              if (trace.success) {
                edc = trace.c;
              } else {
                edc = trace.c - 1;
              }
            } else if (horizonAlign === "2") {
              const trace = this.cellOverflow_trace(
                r,
                c,
                c - 1,
                "forward",
                horizonAlign,
                textMetrics
              );
              edc = c;

              if (trace.success) {
                stc = trace.c;
              } else {
                stc = trace.c + 1;
              }
            }
          } else {
            stc = c;
            edc = c;
          }

          // the text is drawn with its last column, which has to be drawn
          while (edc > c && this.sheetCtx.config?.colhidden?.[edc] != null) {
            edc -= 1;
          }

          if ((stc <= colEnd || edc >= colStart) && stc < edc) {
            const item = {
              r,
              stc,
              edc,
            };

            if (_.isNil(map[r])) {
              map[r] = {};
            }

            map[r][c] = item;

            hasCellOver = true;
          }
        }
      }

      this.cellOverflowMapCache[r] = hasCellOver ? map[r] : {};
    }

    return map;
  }

  /** Arguments for registered cell decorators (modules/extensions.ts). */
  decoratorArgs(
    renderCtx: CanvasRenderingContext2D,
    r: number,
    c: number,
    cell: any,
    startX: number,
    startY: number,
    endX: number,
    endY: number,
    offsetLeft: number,
    offsetTop: number
  ): CellDecoratorArgs {
    return {
      ctx: this.sheetCtx,
      renderCtx,
      r,
      c,
      cell,
      x: startX + offsetLeft,
      y: startY + offsetTop,
      w: endX - startX,
      h: endY - startY,
      zoom: this.sheetCtx.zoomRatio,
    };
  }

  nullCellRender(
    r: number,
    c: number,
    startY: number,
    startX: number,
    endY: number,
    endX: number,
    renderCtx: CanvasRenderingContext2D,
    afCompute: any,
    cfCompute: any,
    offsetLeft: number,
    offsetTop: number,
    dynamicArrayCompute: any,
    cellOverflowMap: any,
    colStart: number,
    colEnd: number,
    scrollHeight: number,
    scrollWidth: number,
    bodrder05: any,
    isMerge = false
  ) {
    const checksCF = checkCF(r, c, cfCompute);
    const flowdata = getFlowdata(this.sheetCtx);
    if (!flowdata) return;

    const borderfix = getBorderFix();

    let fillStyle = normalizedAttr(flowdata, r, c, "bg");

    // if (checksAF?.[1] {

    //   fillStyle = checksAF[1];
    // }

    if (!_.isNil(checksCF) && !_.isNil(checksCF.cellColor)) {
      fillStyle = checksCF.cellColor;
    }

    // if (flowdata?.[r]?.[c]?.tc) {

    //   fillStyle = flowdata[r][c].tc;
    // }

    renderCtx.fillStyle =
      resolveCellFill(this.sheetCtx, fillStyle) ??
      getCanvasTheme(this.sheetCtx).cellBackground;

    const cellsize = [
      startX + offsetLeft + borderfix[0],
      startY + offsetTop + borderfix[1],
      endX - startX + borderfix[2] - (isMerge ? 1 : 0),
      endY - startY + borderfix[3],
    ];

    if (
      this.sheetCtx.hooks.beforeRenderCell?.(
        flowdata[r][c],
        {
          row: r,
          column: c,
          startX: cellsize[0],
          startY: cellsize[1],
          endX: cellsize[2] + cellsize[0],
          endY: cellsize[3] + cellsize[1],
        },
        renderCtx
      ) === false
    ) {
      return;
    }

    renderCtx.fillRect(cellsize[0], cellsize[1], cellsize[2], cellsize[3]);
    drawCFDecorations(
      renderCtx,
      checksCF,
      startX + offsetLeft,
      startY + offsetTop,
      endX - startX,
      endY - startY,
      this.sheetCtx.zoomRatio
    );
    const decor = hasCellDecorators()
      ? this.decoratorArgs(
          renderCtx,
          r,
          c,
          flowdata[r]?.[c],
          startX,
          startY,
          endX,
          endY,
          offsetLeft,
          offsetTop
        )
      : null;
    if (decor) {
      drawCellBackgroundDecorators(decor);
      drawCellContentDecorators(decor);
    }

    if (`${r}_${c}` in dynamicArrayCompute) {
      const value = dynamicArrayCompute[`${r}_${c}`].v;

      renderCtx.fillStyle = getCanvasTheme(this.sheetCtx).cellText;

      const fontset = defaultFont(
        this.sheetCtx.defaultFontSize,
        defaultFontFamily(this.sheetCtx)
      );
      renderCtx.font = fontset;

      const horizonAlignPos = startX + 4 + offsetLeft;

      const verticalAlignPos = endY + offsetTop - 2;
      renderCtx.textBaseline = "bottom";

      renderCtx.fillText(
        _.isNil(value) ? "" : value,
        horizonAlignPos,
        verticalAlignPos
      );
    }

    // data validation on an empty cell: placeholder text, blank markers
    const dvIndex = getSheetIndex(this.sheetCtx, this.sheetCtx.currentSheetId);
    if (
      dvIndex != null &&
      this.sheetCtx.luckysheetfile[dvIndex]?.dataVerification?.[`${r}_${c}`] &&
      !(`${r}_${c}` in dynamicArrayCompute)
    ) {
      const dvRect = {
        x: startX + offsetLeft,
        y: startY + offsetTop,
        w: endX - startX,
        h: endY - startY,
      };
      const theme = getCanvasTheme(this.sheetCtx);
      drawCellPlaceholder(
        this.sheetCtx,
        renderCtx,
        r,
        c,
        dvRect,
        theme.headerText
      );
      drawDataVerificationMarks(
        this.sheetCtx,
        renderCtx,
        r,
        c,
        null,
        dvRect,
        theme.commentMarker
      );
      drawDropdownArrow(
        this.sheetCtx,
        renderCtx,
        r,
        c,
        dvRect,
        theme.headerText
      );
    }

    if (flowdata?.[r]?.[c]?.ps) {
      drawCornerMark(
        renderCtx,
        "tr",
        startX + offsetLeft,
        startY + offsetTop,
        endX - startX,
        6 * this.sheetCtx.zoomRatio,
        getCanvasTheme(this.sheetCtx).commentMarker
      );
    }

    const cellOverflow_colInObj = this.cellOverflow_colIn(
      cellOverflowMap,
      r,
      c,
      colStart,
      colEnd
    );

    if (
      cellOverflow_colInObj.colLast &&
      !_.isNil(cellOverflow_colInObj.rowIndex) &&
      !_.isNil(cellOverflow_colInObj.colIndex) &&
      !_.isNil(cellOverflow_colInObj.stc) &&
      !_.isNil(cellOverflow_colInObj.edc)
    ) {
      this.cellOverflowRender(
        cellOverflow_colInObj.rowIndex,
        cellOverflow_colInObj.colIndex,
        cellOverflow_colInObj.stc,
        cellOverflow_colInObj.edc,
        renderCtx,
        scrollHeight,
        scrollWidth,
        offsetLeft,
        offsetTop,
        afCompute,
        cfCompute
      );
    }

    if (!cellOverflow_colInObj.colIn || cellOverflow_colInObj.colLast) {
      if (
        !this.sheetCtx.luckysheetcurrentisPivotTable &&
        this.sheetCtx.showGridLines
      ) {
        this.gridLine(
          renderCtx,
          endX + offsetLeft - 2 + bodrder05,
          startY + offsetTop,
          endX + offsetLeft - 2 + bodrder05,
          endY + offsetTop - this.gridLineTrim(endY)
        );
      }
    }

    if (
      !this.sheetCtx.luckysheetcurrentisPivotTable &&
      this.sheetCtx.showGridLines
    ) {
      this.gridLine(
        renderCtx,
        startX + offsetLeft - 1,
        endY + offsetTop - 2 + bodrder05,
        endX + offsetLeft - 1,
        endY + offsetTop - 2 + bodrder05
      );
    }

    if (decor) drawCellForegroundDecorators(decor);

    this.sheetCtx.hooks.afterRenderCell?.(
      flowdata[r][c],
      {
        row: r,
        column: c,
        startY: cellsize[1],
        startX: cellsize[0],
        endY: cellsize[3] + cellsize[1],
        endX: cellsize[2] + cellsize[0],
      },
      renderCtx
    );
  }

  cellRender(
    r: number,
    c: number,
    startY: number,
    startX: number,
    endY: number,
    endX: number,
    value: any,
    renderCtx: CanvasRenderingContext2D,
    afCompute: any,
    cfCompute: any,
    offsetLeft: number,
    offsetTop: number,
    dynamicArrayCompute: any,
    cellOverflowMap: any,
    colStart: number,
    colEnd: number,
    scrollHeight: number,
    scrollWidth: number,
    bodrder05: number,
    isMerge = false
  ) {
    const flowdata = getFlowdata(this.sheetCtx);
    if (!flowdata) {
      return;
    }
    const cell = flowdata[r][c];
    const cellWidth = endX - startX - 2;
    const cellHeight = endY - startY - 2;
    const space_width = 2;
    const space_height = 2;

    const horizonAlign = Number(normalizedAttr(flowdata, r, c, "ht"));

    const verticalAlign = Number(normalizedAttr(flowdata, r, c, "vt"));

    // const checksAF = alternateformat.checksAF(r, c, afCompute);
    const checksAF: any = {};

    const checksCF = checkCF(r, c, cfCompute);

    let fillStyle = normalizedAttr(flowdata, r, c, "bg");
    // if (checksAF?.[1]) {

    //   fillStyle = checksAF[1];
    // }
    if (!_.isNil(checksCF) && !_.isNil(checksCF.cellColor)) {
      fillStyle = checksCF.cellColor;
    }
    renderCtx.fillStyle =
      resolveCellFill(this.sheetCtx, fillStyle) ??
      getCanvasTheme(this.sheetCtx).cellBackground;

    const borderfix = getBorderFix();

    const cellsize = [
      startX + offsetLeft + borderfix[0],
      startY + offsetTop + borderfix[1],
      endX - startX + borderfix[2] - (isMerge ? 1 : 0),
      endY - startY + borderfix[3],
    ];

    if (
      this.sheetCtx.hooks.beforeRenderCell?.(
        flowdata[r][c],
        {
          row: r,
          column: c,
          startY: cellsize[1],
          startX: cellsize[0],
          endY: cellsize[3] + cellsize[1],
          endX: cellsize[2] + cellsize[0],
        },
        renderCtx
      ) === false
    ) {
      return;
    }

    renderCtx.fillRect(cellsize[0], cellsize[1], cellsize[2], cellsize[3]);

    const index = getSheetIndex(
      this.sheetCtx,
      this.sheetCtx.currentSheetId
    ) as number;

    const { dataVerification } = this.sheetCtx.luckysheetfile[index];

    // data validation: invalid marker and Circle Invalid Data
    if (dataVerification?.[`${r}_${c}`]) {
      drawDataVerificationMarks(
        this.sheetCtx,
        renderCtx,
        r,
        c,
        value,
        {
          x: startX + offsetLeft,
          y: startY + offsetTop,
          w: endX - startX,
          h: endY - startY,
        },
        getCanvasTheme(this.sheetCtx).commentMarker
      );
      drawDropdownArrow(
        this.sheetCtx,
        renderCtx,
        r,
        c,
        {
          x: startX + offsetLeft,
          y: startY + offsetTop,
          w: endX - startX,
          h: endY - startY,
        },
        getCanvasTheme(this.sheetCtx).headerText
      );
    }

    if (cell?.ps) {
      drawCornerMark(
        renderCtx,
        "tr",
        startX + offsetLeft,
        startY + offsetTop,
        endX - startX,
        6 * this.sheetCtx.zoomRatio,
        getCanvasTheme(this.sheetCtx).commentMarker
      );
    }

    if (cell?.qp === 1 && isRealNum(cell?.v)) {
      drawCornerMark(
        renderCtx,
        "tl",
        startX + offsetLeft,
        startY + offsetTop,
        endX - startX,
        6 * this.sheetCtx.zoomRatio,
        getCanvasTheme(this.sheetCtx).numberAsTextMarker
      );
    }

    let cellOverflow_bd_r_render = true;
    const cellOverflow_colInObj = this.cellOverflow_colIn(
      cellOverflowMap,
      r,
      c,
      colStart,
      colEnd
    );

    const checkbox = dataVerification?.[`${r}_${c}`]?.type === "checkbox";
    let cellDecor: CellDecoratorArgs | null = null;
    if (!checkbox) {
      // conditional formatting: data bar, icon and border
      drawCFDecorations(
        renderCtx,
        checksCF,
        startX + offsetLeft,
        startY + offsetTop,
        endX - startX,
        endY - startY,
        this.sheetCtx.zoomRatio
      );
      cellDecor = hasCellDecorators()
        ? this.decoratorArgs(
            renderCtx,
            r,
            c,
            cell,
            startX,
            startY,
            endX,
            endY,
            offsetLeft,
            offsetTop
          )
        : null;
      if (cellDecor) drawCellBackgroundDecorators(cellDecor);
    }

    let textPending = false;
    if (cellOverflow_colInObj.colIn) {
      if (
        cellOverflow_colInObj.colLast &&
        !_.isNil(cellOverflow_colInObj.rowIndex) &&
        !_.isNil(cellOverflow_colInObj.colIndex) &&
        !_.isNil(cellOverflow_colInObj.stc) &&
        !_.isNil(cellOverflow_colInObj.edc)
      ) {
        this.cellOverflowRender(
          cellOverflow_colInObj.rowIndex,
          cellOverflow_colInObj.colIndex,
          cellOverflow_colInObj.stc,
          cellOverflow_colInObj.edc,
          renderCtx,
          scrollHeight,
          scrollWidth,
          offsetLeft,
          offsetTop,
          afCompute,
          cfCompute
        );
      } else {
        cellOverflow_bd_r_render = false;
      }
    } else if (checkbox) {
      const pos_x = startX + offsetLeft;
      const pos_y = startY + offsetTop + 1;

      renderCtx.save();
      renderCtx.beginPath();
      renderCtx.rect(pos_x, pos_y, cellWidth, cellHeight);
      renderCtx.clip();
      renderCtx.scale(this.sheetCtx.zoomRatio, this.sheetCtx.zoomRatio);
      // the label uses the default font (cells drawn before may leave theirs)
      renderCtx.font = defaultFont(
        this.sheetCtx.defaultFontSize,
        defaultFontFamily(this.sheetCtx)
      );
      renderCtx.textAlign = "start";

      const measureText = getMeasureText(value, renderCtx, this.sheetCtx);
      const textMetrics = measureText.width + 14;
      const oneLineTextHeight =
        measureText.actualBoundingBoxDescent +
        measureText.actualBoundingBoxAscent;

      let horizonAlignPos = pos_x + space_width;
      if (horizonAlign === 0) {
        horizonAlignPos = pos_x + cellWidth / 2 - textMetrics / 2;
      } else if (horizonAlign === 2) {
        horizonAlignPos = pos_x + cellWidth - space_width - textMetrics;
      }

      const verticalCellHeight =
        cellHeight > oneLineTextHeight ? cellHeight : oneLineTextHeight;

      let verticalAlignPos_text = pos_y + verticalCellHeight - space_height;
      renderCtx.textBaseline = "bottom";
      let verticalAlignPos_checkbox =
        verticalAlignPos_text - 13 * this.sheetCtx.zoomRatio;

      if (verticalAlign === 0) {
        verticalAlignPos_text = pos_y + verticalCellHeight / 2;
        renderCtx.textBaseline = "middle";
        verticalAlignPos_checkbox =
          verticalAlignPos_text - 6 * this.sheetCtx.zoomRatio;
      } else if (verticalAlign === 1) {
        verticalAlignPos_text = pos_y + space_height;
        renderCtx.textBaseline = "top";
        verticalAlignPos_checkbox =
          verticalAlignPos_text + 1 * this.sheetCtx.zoomRatio;
      }

      horizonAlignPos /= this.sheetCtx.zoomRatio;
      verticalAlignPos_text /= this.sheetCtx.zoomRatio;
      verticalAlignPos_checkbox /= this.sheetCtx.zoomRatio;

      renderCtx.lineWidth = 1;
      renderCtx.strokeStyle = getCanvasTheme(this.sheetCtx).checkboxStroke;
      renderCtx.strokeRect(horizonAlignPos, verticalAlignPos_checkbox, 10, 10);

      if (dataVerification[`${r}_${c}`].checked) {
        renderCtx.beginPath();
        renderCtx.lineTo(horizonAlignPos + 1, verticalAlignPos_checkbox + 6);
        renderCtx.lineTo(horizonAlignPos + 4, verticalAlignPos_checkbox + 9);
        renderCtx.lineTo(horizonAlignPos + 9, verticalAlignPos_checkbox + 2);
        renderCtx.stroke();
        renderCtx.closePath();
      }

      renderCtx.fillStyle = resolveCellTextColor(
        this.sheetCtx,
        normalizedAttr(flowdata, r, c, "fc"),
        fillStyle
      );
      renderCtx.fillText(
        _.isNil(value) ? "" : value,
        horizonAlignPos + 14,
        verticalAlignPos_text
      );

      renderCtx.restore();
    } else {
      textPending = true;
    }
    // a registered decorator (image in cell, checkbox, sparkline, ...) may
    // draw the content instead of the text
    if (textPending && !(cellDecor && drawCellContentDecorators(cellDecor))) {
      const pos_x = startX + offsetLeft;
      const pos_y = startY + offsetTop + 1;

      const textInfo = cell
        ? getCellTextInfo(
            fitNumberCell(
              cfTextCell(cell, checksCF),
              cellWidth - 2 * space_width,
              renderCtx,
              this.sheetCtx
            ),
            renderCtx,
            this.sheetCtx,
            {
              cellWidth,
              cellHeight,
              space_width:
                space_width + cellIndent(cell, this.sheetCtx.zoomRatio),
              space_height,
              r,
              c,
            },
            this.sheetCtx
          )
        : undefined;

      // Text that provably stays inside the cell needs no clip region, which
      // saves a save()/clip()/restore() round trip for most cells.
      const { zoomRatio } = this.sheetCtx;
      const noClip =
        (zoomRatio === 1 || this.baseTransform != null) &&
        textFitsCell(textInfo, cell, cellWidth, cellHeight);
      if (noClip) {
        if (zoomRatio !== 1) renderCtx.scale(zoomRatio, zoomRatio);
      } else {
        renderCtx.save();
        renderCtx.beginPath();
        renderCtx.rect(pos_x, pos_y, cellWidth, cellHeight);
        renderCtx.clip();
        renderCtx.scale(zoomRatio, zoomRatio);
      }

      renderCtx.fillStyle = resolveCellTextColor(
        this.sheetCtx,
        normalizedAttr(flowdata, r, c, "fc"),
        fillStyle
      );

      if (checksAF?.[0]) {
        [renderCtx.fillStyle] = checksAF;
      }

      if (checksCF?.textColor) {
        renderCtx.fillStyle = resolveCellTextColor(
          this.sheetCtx,
          checksCF.textColor,
          fillStyle
        );
      }

      // Number-format colour ([Red], [Color10], conditional sections)
      const fc = getCellFormatColor(cell);
      if (fc)
        renderCtx.fillStyle = resolveCellTextColor(
          this.sheetCtx,
          fc,
          fillStyle
        );

      this.cellTextRender(textInfo, renderCtx, {
        pos_x,
        pos_y,
        bg: fillStyle,
      });

      if (!noClip) {
        renderCtx.restore();
      } else if (zoomRatio !== 1) {
        renderCtx.setTransform(this.baseTransform!);
      }
    }

    if (cellOverflow_bd_r_render) {
      if (
        !this.sheetCtx.luckysheetcurrentisPivotTable &&
        this.sheetCtx.showGridLines
      ) {
        this.gridLine(
          renderCtx,
          endX + offsetLeft - 2 + bodrder05,
          startY + offsetTop,
          endX + offsetLeft - 2 + bodrder05,
          endY + offsetTop - this.gridLineTrim(endY)
        );
      }
    }

    if (
      !this.sheetCtx.luckysheetcurrentisPivotTable &&
      this.sheetCtx.showGridLines
    ) {
      this.gridLine(
        renderCtx,
        startX + offsetLeft - 1,
        endY + offsetTop - 2 + bodrder05,
        endX + offsetLeft - 1,
        endY + offsetTop - 2 + bodrder05
      );
    }

    if (cellDecor) drawCellForegroundDecorators(cellDecor);

    this.sheetCtx.hooks.afterRenderCell?.(
      flowdata[r]?.[c],
      {
        row: r,
        column: c,
        startX: cellsize[0],
        startY: cellsize[1],
        endX: cellsize[2] + cellsize[0],
        endY: cellsize[3] + cellsize[1],
      },
      renderCtx
    );
  }

  cellOverflowRender(
    r: number,
    c: number,
    stc: number,
    edc: number,
    renderCtx: CanvasRenderingContext2D,
    scrollHeight: number,
    scrollWidth: number,
    offsetLeft: number,
    offsetTop: number,
    // eslint-disable-next-line @typescript-eslint/no-unused-vars
    afCompute: any,
    cfCompute: any
  ) {
    let startY;
    if (r === 0) {
      startY = -scrollHeight - 1;
    } else {
      startY = this.sheetCtx.visibledatarow[r - 1] - scrollHeight - 1;
    }

    const endY = this.sheetCtx.visibledatarow[r] - scrollHeight;

    let startX;
    if (stc === 0) {
      startX = -scrollWidth;
    } else {
      startX = this.sheetCtx.visibledatacolumn[stc - 1] - scrollWidth;
    }

    const endX = this.sheetCtx.visibledatacolumn[edc] - scrollWidth;

    //
    const flowdata = getFlowdata(this.sheetCtx);
    if (!flowdata) {
      return;
    }
    const cell = flowdata[r][c];
    const cellWidth = endX - startX - 2;
    const cellHeight = endY - startY - 2;
    const space_width = 2;
    const space_height = 2;

    const pos_x = startX + offsetLeft;
    const pos_y = startY + offsetTop + 1;

    const fontset = getFontSet(
      cell,
      this.sheetCtx.defaultFontSize,
      this.sheetCtx
    );
    renderCtx.font = fontset;

    renderCtx.save();
    renderCtx.beginPath();
    renderCtx.rect(pos_x, pos_y, cellWidth, cellHeight);
    renderCtx.clip();
    renderCtx.scale(this.sheetCtx.zoomRatio, this.sheetCtx.zoomRatio);

    const checksCF: any = checkCF(r, c, cfCompute);

    const textInfo = cell
      ? getCellTextInfo(
          cfTextCell(cell, checksCF),
          renderCtx,
          this.sheetCtx,
          {
            cellWidth,
            cellHeight,
            space_width:
              space_width + cellIndent(cell, this.sheetCtx.zoomRatio),
            space_height,
            r,
            c,
          },
          this.sheetCtx
        )
      : undefined;

    // const checksAF = alternateformat.checksAF(r, c, afCompute);
    const checksAF: any = {};

    renderCtx.fillStyle = resolveCellTextColor(
      this.sheetCtx,
      normalizedAttr(flowdata, r, c, "fc"),
      cell?.bg
    );

    if (checksAF?.[0]) {
      [renderCtx.fillStyle] = checksAF;
    }

    if (checksCF?.textColor) {
      renderCtx.fillStyle = resolveCellTextColor(
        this.sheetCtx,
        checksCF.textColor,
        checksCF.cellColor ?? cell?.bg
      );
    }

    const formatColor = getCellFormatColor(cell);
    if (formatColor) {
      renderCtx.fillStyle = resolveCellTextColor(
        this.sheetCtx,
        formatColor,
        checksCF?.cellColor ?? cell?.bg
      );
    }

    this.cellTextRender(textInfo, renderCtx, {
      pos_x,
      pos_y,
      bg: cell?.bg,
    });

    renderCtx.restore();
  }

  /**
   * The columns a text of width `textMetrics` runs over from `curC`, seen from
   * `traceC` on ("forward" is to the left). With `success` the text ends in
   * column `c`, else column `c` stops it.
   */
  cellOverflow_trace(
    r: number,
    curC: number,
    traceC: number,
    traceDir: string,
    horizonAlign: string,
    textMetrics: number
  ): any {
    const data = getFlowdata(this.sheetCtx);
    if (!data) return {};
    const columns = this.sheetCtx.visibledatacolumn;
    const leftOf = (c: number) => (c - 1 < 0 ? 0 : columns[c - 1]);

    let textStart = leftOf(curC);
    let textEnd = columns[curC];
    const w = textMetrics - (textEnd - textStart);
    if (horizonAlign === "0") {
      textStart -= w / 2;
      textEnd += w / 2;
    } else if (horizonAlign === "1") {
      textEnd += w;
    } else if (horizonAlign === "2") {
      textStart -= w;
    }

    const toLeft = traceDir === "forward";
    const step = toLeft ? -1 : 1;
    const row = data[r];
    for (let c = traceC; ; c += step) {
      if (c < 0 || c > row.length - 1) return { success: false, r, c };
      const cell = row[c];
      if (!isBlankForText(cell)) {
        return { success: false, r, c };
      }
      const passes = toLeft ? textStart < leftOf(c) : textEnd > columns[c];
      if (!passes) {
        const reaches = toLeft ? textStart < columns[c] : textEnd > leftOf(c);
        return { success: reaches, r, c };
      }
    }
  }

  cellOverflow_colIn(
    map: any,
    r: number,
    c: number,
    col_st: number,
    col_ed: number
  ) {
    let colIn = false;
    let colLast = false;
    let rowIndex: number | undefined;
    let colIndex: number | undefined;
    let stc: number | undefined;
    let edc: number | undefined;

    // Only overflow ranges of row r can contain (r, c).
    const row = map?.[r];
    if (row) {
      const ckeys = Object.keys(row);
      for (let i = 0; i < ckeys.length; i += 1) {
        const mapItem = row[ckeys[i]];
        if (c >= mapItem.stc && c <= mapItem.edc) {
          colIn = true;
          rowIndex = r;
          colIndex = Number(ckeys[i]);
          stc = mapItem.stc;
          edc = mapItem.edc;

          if (c === edc || c === col_ed) {
            colLast = true;
            break;
          }
        }
      }
    }

    return {
      colIn,
      colLast,
      rowIndex,
      colIndex,
      stc,
      edc,
    };
  }

  cellTextRender(textInfo: any, ctx: CanvasRenderingContext2D, option: any) {
    if (!textInfo) {
      return;
    }
    const { values } = textInfo;
    const { pos_x } = option;
    const { pos_y } = option;
    if (!values) {
      return;
    }
    // console.log(textInfo, pos_x, pos_y, values[0].width, values[0].left, ctx);

    // for(let i=0;i<values.length;i++){
    //     let word = values[i];
    //     ctx.font = word.style;
    //     ctx.fillText(word.content, (pos_x + word.left)/this.sheetCtx.zoomRatio, (pos_y+word.top)/this.sheetCtx.zoomRatio);
    // }

    // ctx.fillStyle = "rgba(255,255,0,0.2)";
    // ctx.fillRect((pos_x + values[0].left)/this.sheetCtx.zoomRatio, (pos_y+values[0].top-values[0].asc)/this.sheetCtx.zoomRatio, textInfo.textWidthAll, textInfo.textHeightAll)

    if (textInfo.rotate !== 0 && textInfo.type !== "verticalWrap") {
      ctx.save();
      ctx.translate(
        (pos_x + textInfo.textLeftAll) / this.sheetCtx.zoomRatio,
        (pos_y + textInfo.textTopAll) / this.sheetCtx.zoomRatio
      );
      ctx.rotate((-textInfo.rotate * Math.PI) / 180);
      ctx.translate(
        -(textInfo.textLeftAll + pos_x) / this.sheetCtx.zoomRatio,
        -(pos_y + textInfo.textTopAll) / this.sheetCtx.zoomRatio
      );
    }

    for (let i = 0; i < values.length; i += 1) {
      const word = values[i];
      if (word.inline === true && word.style) {
        ctx.font = word.style.fontset;
        ctx.fillStyle = resolveCellTextColor(
          this.sheetCtx,
          word.style.fc,
          option.bg
        );
      } else {
        ctx.font = word.style;
      }

      const txt = _.isPlainObject(word.content) ? word.content.m : word.content;
      ctx.fillText(
        txt,
        (pos_x + word.left) / this.sheetCtx.zoomRatio,
        (pos_y + word.top) / this.sheetCtx.zoomRatio
      );

      if (word.cancelLine) {
        const c = word.cancelLine;
        ctx.beginPath();
        ctx.moveTo(
          Math.floor((pos_x + c.startX) / this.sheetCtx.zoomRatio) + 0.5,
          Math.floor((pos_y + c.startY) / this.sheetCtx.zoomRatio) + 0.5
        );
        ctx.lineTo(
          Math.floor((pos_x + c.endX) / this.sheetCtx.zoomRatio) + 0.5,
          Math.floor((pos_y + c.endY) / this.sheetCtx.zoomRatio) + 0.5
        );
        ctx.lineWidth = Math.max(1, Math.floor(c.fs / 9));
        ctx.strokeStyle = ctx.fillStyle;
        ctx.stroke();
        ctx.closePath();
      }

      if (word.underLine) {
        const underLines = word.underLine;
        for (let a = 0; a < underLines.length; a += 1) {
          const item = underLines[a];
          ctx.beginPath();
          ctx.moveTo(
            Math.floor((pos_x + item.startX) / this.sheetCtx.zoomRatio) + 0.5,
            Math.floor((pos_y + item.startY) / this.sheetCtx.zoomRatio) + 0.5
          );
          ctx.lineTo(
            Math.floor((pos_x + item.endX) / this.sheetCtx.zoomRatio) + 0.5,
            Math.floor((pos_y + item.endY) / this.sheetCtx.zoomRatio) + 0.5
          );
          ctx.lineWidth = Math.max(1, Math.floor(item.fs / 9));
          ctx.strokeStyle = ctx.fillStyle;
          ctx.stroke();
          ctx.closePath();
        }
      }
    }
    if (textInfo.rotate !== 0 && textInfo.type !== "verticalWrap") {
      ctx.restore();
    }
  }

  drawFreezeLine({
    horizontalTop,
    verticalLeft,
  }: {
    horizontalTop?: number;
    verticalLeft?: number;
  }) {
    const renderCtx = this.canvasElement.getContext("2d");
    if (!renderCtx) return;

    renderCtx.save();
    renderCtx.scale(
      this.sheetCtx.devicePixelRatio,
      this.sheetCtx.devicePixelRatio
    );
    // A 1px line in a darker grey on the frozen rows' (columns') last grid
    // line, like Excel; pixel-aligned so it stays sharp at any DPR.
    renderCtx.strokeStyle = getCanvasTheme(this.sheetCtx).freezeLine;
    renderCtx.lineWidth = 1;

    if (horizontalTop) {
      renderCtx.beginPath();
      renderCtx.moveTo(0, horizontalTop + 0.5);
      renderCtx.lineTo(this.canvasElement.width, horizontalTop + 0.5);
      renderCtx.stroke();
      renderCtx.closePath();
    }

    if (verticalLeft) {
      renderCtx.beginPath();
      renderCtx.moveTo(verticalLeft + 0.5, 0);
      renderCtx.lineTo(verticalLeft + 0.5, this.canvasElement.height);
      renderCtx.stroke();
      renderCtx.closePath();
    }

    renderCtx.restore();
  }
}
