/**
 * `<sheetView>` <-> TinySheet's view of a sheet: frozen and split panes, the
 * selection, zoom, grid lines, headings and direction.
 *
 * Frozen panes are counted in rows and columns from the first one shown
 * (the view's topLeftCell). A split is measured in twentieths of a point
 * from the edge of the window, headings included.
 */
import type * as Xlsx from "@lofcz/ts-xlsx/core";
import { getFrozenCells, type Sheet } from "@lofcz/tinysheet-core";
import type { SheetExportContext } from "../ToExcel/buildWorkbook";
import type { SheetImportContext } from "../ToFortuneSheet/importFeatures";
import { decodeCellRef } from "../ToFortuneSheet/FortuneCell";
import {
  isXmlTrue,
  xmlElement,
  xmlTag,
  xmlTags,
} from "../ToFortuneSheet/xmlScan";
import { cellAddress } from "./formulaText";
import { pxToExcelWidth, pxToPoints } from "./units";

const MAX_ROW = 1048576;
const MAX_COLUMN = 16384;

/** Excel's heading sizes in a split position, in twentieths of a point. */
const COLUMN_HEADING = 300;
const ROW_HEADING = 390;

const clamp = (value: unknown, max: number) =>
  Math.min(Math.max(Math.trunc(Number(value)) || 0, 0), max);

type Sizes = Pick<Sheet, "config" | "defaultColWidth" | "defaultRowHeight">;

function rowSize(sheet: Sizes, r: number) {
  if (sheet.config?.rowhidden?.[r] != null) return 0;
  const px = sheet.config?.rowlen?.[r] ?? sheet.defaultRowHeight ?? 19;
  return Math.max(0, pxToPoints(Number(px)) * 20);
}

function columnSize(sheet: Sizes, c: number) {
  if (sheet.config?.colhidden?.[c] != null) return 0;
  const px = sheet.config?.columnlen?.[c] ?? sheet.defaultColWidth ?? 73;
  // a column is its width in whole pixels of 7 to a character
  return Math.max(0, Math.round(pxToExcelWidth(Number(px)) * 7) * 15);
}

/** Position of a split below `count` rows (right of columns) from `first`. */
function splitPosition(
  size: (index: number) => number,
  first: number,
  count: number,
  heading: number
) {
  if (count <= 0) return 0;
  let position = heading;
  for (let i = first; i < first + count; i += 1) position += size(i);
  return Math.round(position);
}

/** How many rows (columns) from `first` a split position leaves in its pane. */
function splitCount(
  size: (index: number) => number,
  first: number,
  position: number,
  heading: number,
  max: number
) {
  let rest = position - heading;
  let count = 0;
  while (first + count < max) {
    const next = size(first + count);
    if (rest < next / 2) break;
    rest -= next;
    count += 1;
    if (rest <= 0) break;
  }
  return Math.max(1, count);
}

type Area = { r1: number; c1: number; r2: number; c2: number };

function areaReference({ r1, c1, r2, c2 }: Area) {
  const first = cellAddress(r1, c1);
  return r1 === r2 && c1 === c2 ? first : `${first}:${cellAddress(r2, c2)}`;
}

/** The selected areas and the active cell, which lies in one of them. */
function selectionOf(sheet: Sheet) {
  const saved = (sheet.luckysheet_select_save ?? []).filter(
    (s) => s?.row?.length && s?.column?.length && s.row[0] != null
  );
  const last = saved[saved.length - 1];
  if (!last) return null;
  const areas = saved.map(({ row, column }) => {
    const [r1, r2] = [clamp(row[0], MAX_ROW - 1), clamp(row[1], MAX_ROW - 1)];
    const [c1, c2] = [
      clamp(column[0], MAX_COLUMN - 1),
      clamp(column[1], MAX_COLUMN - 1),
    ];
    return { r1, c1, r2: Math.max(r1, r2), c2: Math.max(c1, c2) };
  });
  const area = areas[areas.length - 1];
  const inside = (value: unknown, from: number, to: number) =>
    value != null && Number(value) >= from && Number(value) <= to
      ? Math.trunc(Number(value))
      : from;
  return {
    active: cellAddress(
      inside(last.row_focus, area.r1, area.r2),
      inside(last.column_focus, area.c1, area.c2)
    ),
    sqref: areas.map(areaReference).join(" "),
    activeId: areas.length - 1,
  };
}

export function writeSheetViews(ctx: SheetExportContext) {
  const sheet: Sheet = ctx.sheet;
  const { worksheet } = ctx;
  const attrs: string[] = [];
  const view: Partial<Xlsx.SheetView> & Record<string, any> = {
    state: "normal",
  };
  const grid: unknown = sheet.showGridLines;
  if (grid === 0 || grid === "0" || grid === false) {
    view.showGridLines = false;
    attrs.push('showGridLines="0"');
  }
  if (sheet.showRowColHeaders === false) attrs.push('showRowColHeaders="0"');
  if (sheet.rightToLeft) attrs.push('rightToLeft="1"');

  const zoom = Number(sheet.zoomRatio);
  if (Number.isFinite(zoom) && zoom > 0 && zoom !== 1) {
    const scale = Math.max(10, Math.min(400, Math.round(zoom * 100)));
    attrs.push(`zoomScale="${scale}" zoomScaleNormal="${scale}"`);
  }

  const panes = getFrozenCells(sheet);
  const top = clamp(panes.top, MAX_ROW - 1);
  const left = clamp(panes.left, MAX_COLUMN - 1);
  const rows = clamp(panes.rows, MAX_ROW - 1 - top);
  const columns = clamp(panes.columns, MAX_COLUMN - 1 - left);
  const selection = selectionOf(sheet);
  let pane = "";
  let activePane = "";
  if (rows > 0 || columns > 0) {
    if (top > 0 || left > 0)
      attrs.push(`topLeftCell="${cellAddress(top, left)}"`);
    const topLeftCell = cellAddress(
      rows > 0 ? top + rows : 0,
      columns > 0 ? left + columns : 0
    );
    activePane =
      rows > 0 && columns > 0
        ? "bottomRight"
        : rows > 0
          ? "bottomLeft"
          : "topRight";
    let xSplit = columns;
    let ySplit = rows;
    if (panes.split) {
      const headings = sheet.showRowColHeaders !== false;
      xSplit = splitPosition(
        (c) => columnSize(sheet, c),
        left,
        columns,
        headings ? ROW_HEADING : 0
      );
      ySplit = splitPosition(
        (r) => rowSize(sheet, r),
        top,
        rows,
        headings ? COLUMN_HEADING : 0
      );
    } else {
      Object.assign(view, { state: "frozen", xSplit, ySplit, topLeftCell });
    }
    pane =
      "<pane" +
      `${xSplit > 0 ? ` xSplit="${xSplit}"` : ""}` +
      `${ySplit > 0 ? ` ySplit="${ySplit}"` : ""}` +
      ` topLeftCell="${topLeftCell}" activePane="${activePane}"` +
      `${panes.split ? "" : ' state="frozen"'}/>`;
  }
  Object.assign(worksheet.view, view);

  const cells = selection
    ? `<selection${activePane ? ` pane="${activePane}"` : ""} activeCell="${
        selection.active
      }"${
        selection.activeId > 0 ? ` activeCellId="${selection.activeId}"` : ""
      } sqref="${selection.sqref}"/>`
    : "";
  const fixups = (ctx.post.sheetXmlFixups ||= {});
  (fixups[worksheet.id] ||= []).push((xml) =>
    xml.replace(
      /<sheetView\b([^>]*?)(?:\/>|>[\s\S]*?<\/sheetView>)/,
      (_all, written: string) => {
        const selected = /\stabSelected="1"/.test(written)
          ? ' tabSelected="1"'
          : "";
        const list = attrs.map((attr) => ` ${attr}`).join("");
        return `<sheetView${list}${selected} workbookViewId="0">${pane}${cells}</sheetView>`;
      }
    )
  );
}

const MAX_SELECTIONS = 1000;

/** Sheet reader: panes and selection (zoom etc. are read by FortuneSheet). */
export function readSheetView(ctx: SheetImportContext) {
  const views = xmlElement(ctx.files[ctx.sheetFile] ?? "", "sheetViews");
  const view = views && xmlElement(views.inner, "sheetView");
  if (!view) return;
  const sheet = ctx.sheet as unknown as Sheet;
  const pane = xmlTag(view.inner, "pane");
  const frozen = pane && readPanes(sheet, view.attrs, pane);
  if (frozen) sheet.frozen = frozen;
  else delete sheet.frozen;

  const written = xmlTags(view.inner, "selection").map(({ attrs }) => attrs);
  const selection =
    written.find(
      (attrs) => (attrs.pane ?? "topLeft") === (pane?.activePane ?? "topLeft")
    ) ?? written[0];
  if (!selection) return;
  const active = decodeCellRef(selection.activeCell ?? "A1") ?? { r: 0, c: 0 };
  const areas = (selection.sqref ?? selection.activeCell ?? "A1")
    .trim()
    .split(/\s+/)
    .slice(0, MAX_SELECTIONS)
    .map(parseArea)
    .filter((area): area is Area => area != null);
  const at = areas.findIndex(
    ({ r1, c1, r2, c2 }) =>
      active.r >= r1 && active.r <= r2 && active.c >= c1 && active.c <= c2
  );
  // the editor's active cell is in the last area
  if (at >= 0) areas.push(...areas.splice(at, 1));
  else areas.push({ r1: active.r, c1: active.c, r2: active.r, c2: active.c });
  sheet.luckysheet_select_save = areas.map(({ r1, c1, r2, c2 }, i) => ({
    row: [r1, r2],
    column: [c1, c2],
    ...(i === areas.length - 1 && (r1 !== r2 || c1 !== c2)
      ? { row_focus: active.r, column_focus: active.c }
      : {}),
  }));
}

function parseArea(reference: string): Area | null {
  const parts = reference.replace(/\$/g, "").split(":");
  const ends = [parts[0], parts[1] ?? parts[0]].map((part, last) => {
    const m = /^([A-Z]{0,3})(\d{0,7})$/i.exec(part);
    if (!m || part === "") return null;
    // whole rows ("2:3") and columns ("A:B") leave one coordinate out
    const cell = decodeCellRef(`${m[1] || "A"}${m[2] || "1"}`);
    if (!cell) return null;
    return {
      r: m[2] ? cell.r : last ? MAX_ROW - 1 : 0,
      c: m[1] ? cell.c : last ? MAX_COLUMN - 1 : 0,
    };
  });
  const [a, b] = ends;
  if (!a || !b) return null;
  const area = {
    r1: Math.min(a.r, b.r),
    c1: Math.min(a.c, b.c),
    r2: Math.max(a.r, b.r),
    c2: Math.max(a.c, b.c),
  };
  return area.r2 < MAX_ROW && area.c2 < MAX_COLUMN ? area : null;
}

function readPanes(
  sheet: Sheet,
  view: Record<string, string>,
  pane: Record<string, string>
): Sheet["frozen"] {
  const x = Number(pane.xSplit ?? 0);
  const y = Number(pane.ySplit ?? 0);
  const hasColumns = x > 0;
  const hasRows = y > 0;
  if (!hasColumns && !hasRows) return undefined;
  const first = decodeCellRef(view.topLeftCell ?? "A1") ?? { r: 0, c: 0 };
  const top = hasRows ? first.r : 0;
  const left = hasColumns ? first.c : 0;
  const split = !/^frozen/.test(pane.state ?? "split");
  const headings =
    view.showRowColHeaders == null || isXmlTrue(view.showRowColHeaders);
  const rows = split
    ? splitCount(
        (r) => rowSize(sheet, r),
        top,
        y,
        headings ? COLUMN_HEADING : 0,
        MAX_ROW - 1
      )
    : Math.max(1, Math.round(y));
  const columns = split
    ? splitCount(
        (c) => columnSize(sheet, c),
        left,
        x,
        headings ? ROW_HEADING : 0,
        MAX_COLUMN - 1
      )
    : Math.max(1, Math.round(x));
  return {
    type:
      hasRows && hasColumns
        ? "rangeBoth"
        : hasRows
          ? "rangeRow"
          : "rangeColumn",
    range: {
      row_focus: hasRows ? Math.min(top + rows, MAX_ROW) - 1 : 0,
      column_focus: hasColumns ? Math.min(left + columns, MAX_COLUMN) - 1 : 0,
    },
    ...(split || top > 0 || left > 0 ? { top, left } : {}),
    ...(split ? { split: true } : {}),
  };
}
