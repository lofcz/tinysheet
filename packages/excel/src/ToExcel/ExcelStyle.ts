/**
 * Cell writers: values, formulas, number formats, fonts, fills, alignment,
 * rich text, hyperlinks and notes.
 */
import { genarate, notePlainText } from "@lofcz/tinysheet-core";
import type * as Xlsx from "@lofcz/ts-xlsx/core";
import {
  alignmentConvert,
  cellNumberFormat,
  fillConvert,
  fontConvert,
  protectionConvert,
} from "./ExcelConvert";
import { cellAddress, toExcelFormula } from "../common/formulaText";
import type { SheetExportContext } from "./buildWorkbook";
import type { XlsxPostProcessContext } from "./postProcessors";
import { isSyntaxError, isWritableFormula } from "./writableFormula";
import {
  REL_NS,
  ensureNamespace,
  escapeXmlAttr,
  findElement,
  insertWorksheetElement,
  xmlText,
} from "./xlsxParts";

const ERROR_VALUES = new Set([
  "#NULL!",
  "#DIV/0!",
  "#VALUE!",
  "#REF!",
  "#NAME?",
  "#NUM!",
  "#N/A",
  "#GETTING_DATA",
  "#SPILL!",
  "#CALC!",
  "#FIELD!",
  "#BLOCKED!",
  "#CONNECT!",
  "#BUSY!",
  "#UNKNOWN!",
]);
const MAX_ERROR_LENGTH = "#GETTING_DATA".length;

const MAX_ROW = 1048576;
const MAX_COLUMN = 16384;

/** Excel's limit for the text of one cell. */
export const MAX_CELL_TEXT = 32767;

const clampText = (s: string) =>
  s.length > MAX_CELL_TEXT ? s.slice(0, MAX_CELL_TEXT) : s;

/** Rich-text runs cut to MAX_CELL_TEXT characters in total. */
function clampRuns(runs: Xlsx.RichTextRun[]) {
  let left = MAX_CELL_TEXT;
  const out: Xlsx.RichTextRun[] = [];
  runs.forEach((run) => {
    if (left <= 0) return;
    const text = run.text.length > left ? run.text.slice(0, left) : run.text;
    left -= text.length;
    out.push(text === run.text ? run : { ...run, text });
  });
  return out;
}

const isGeneral = (fa: any) =>
  fa == null || fa === "" || String(fa).toLowerCase() === "general";

function isInlineString(cell: any) {
  return cell?.ct?.t === "inlineStr" && Array.isArray(cell.ct.s);
}

function inlineText(cell: any) {
  const runs = cell.ct.s as any[];
  return runs.length === 1
    ? String(runs[0]?.v ?? "")
    : runs.map((run) => run?.v ?? "").join("");
}

function toNumber(v: any): number | null {
  if (typeof v === "number") return Number.isFinite(v) ? v : null;
  if (typeof v === "string" && v.trim() !== "" && !Number.isNaN(Number(v))) {
    return Number(v);
  }
  return null;
}

function toBoolean(v: any): boolean | null {
  if (typeof v === "boolean") return v;
  if (v === 1 || v === "1" || String(v).toUpperCase() === "TRUE") return true;
  if (v === 0 || v === "0" || String(v).toUpperCase() === "FALSE") return false;
  return null;
}

function errorValue(v: any): Xlsx.ErrorValue | null {
  const text = String(v ?? "");
  // a long text is not changed to upper case for every cell that has it
  if (text[0] !== "#" || text.length > MAX_ERROR_LENGTH) return null;
  const s = text.toUpperCase();
  return ERROR_VALUES.has(s) ? ({ error: s } as Xlsx.ErrorValue) : null;
}

/** The plain (non-formula) value of a cell in the ts-xlsx model. */
export function plainCellValue(cell: any): Xlsx.CellValue {
  if (isInlineString(cell)) return inlineText(cell);
  const { v } = cell;
  const t = cell.ct?.t;
  if (v == null || (typeof v === "number" && Number.isNaN(v))) {
    return cell.m != null && cell.m !== "" ? String(cell.m) : null;
  }
  if (t === "e" || (typeof v === "string" && errorValue(v) && t !== "s")) {
    return errorValue(v) ?? String(v);
  }
  if (t === "b" || typeof v === "boolean") {
    const b = toBoolean(v);
    return b == null ? String(v) : b;
  }
  if (typeof v === "number") return v;
  if (t === "n" || t === "d") {
    const n = toNumber(v);
    if (n != null) return n;
  }
  return String(v);
}

function richText(cell: any): Xlsx.RichTextRun[] | null {
  const runs = (cell.ct.s as any[]).filter((run) => run && run.v != null);
  if (runs.length === 0) return null;
  const styled = runs.some((run) => fontConvert(run));
  if (!styled) return null;
  return runs.map((run) => {
    const text: { text: string; font?: Xlsx.Font } = {
      text: String(run.v).replace(/\r\n/g, "\n"),
    };
    const font = fontConvert(run);
    if (font) text.font = font;
    return text;
  });
}

function quoteSheet(name: string) {
  if (/^'.*'$/.test(name)) return name;
  if (
    /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) &&
    // names that read as a reference (AB12, R1C1, RC) or a boolean
    !/^(?:[A-Za-z]{1,3}\d+|r\d*(?:c\d*)?|c\d*|true|false)$/i.test(name)
  )
    return name;
  return `'${name.replace(/'/g, "''")}'`;
}

/**
 * Hyperlink target for Xlsx. Internal targets start with "#" and are
 * turned into `location` attributes by postProcessXlsx.
 */
export function hyperlinkTarget(link: any, sheetName: string): string | null {
  const address = String(link?.linkAddress ?? "").trim();
  if (!address) return null;
  if (link.linkType === "sheet") return `#${quoteSheet(address)}!A1`;
  if (link.linkType === "cellrange") {
    const bang = address.lastIndexOf("!");
    if (bang > 0) {
      return `#${quoteSheet(address.slice(0, bang))}!${address.slice(
        bang + 1
      )}`;
    }
    return `#${quoteSheet(sheetName)}!${address}`;
  }
  if (/^[a-z][a-z0-9+.-]*:/i.test(address)) return address;
  if (/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(address)) return `mailto:${address}`;
  return `https://${address}`;
}

/** Office's limits for a hyperlink ([MS-OI29500] 18.3.1.47, Excel's 2079). */
const MAX_LINK_TARGET = 2079;
const MAX_LINK_TOOLTIP = 255;

/** The link as Excel accepts it; null when its target is too long. */
function excelLink(link: any, sheetName: string) {
  const target = hyperlinkTarget(link, sheetName);
  if (!target || target.length > MAX_LINK_TARGET) return null;
  const tooltip = link.linkTooltip
    ? xmlText(String(link.linkTooltip).slice(0, MAX_LINK_TOOLTIP))
    : "";
  return { target, ...(tooltip ? { tooltip } : {}) };
}

const hasFormula = (cell: any) =>
  cell.f != null && String(cell.f).trim() !== "";

/** What the editor shows for a formula it cannot parse. */
const SYNTAX_ERROR = "#ERROR!";

const isUnparsed = (cell: any) =>
  cell.v === SYNTAX_ERROR && isSyntaxError(String(cell.f));

/** Whether the cell is written as a formula, not as the value it shows. */
function writesFormula(ctx: SheetExportContext, cell: any) {
  return (
    hasFormula(cell) &&
    isWritableFormula(String(cell.f), ctx.post) &&
    !isUnparsed(cell)
  );
}

/** Excel's limit of hyperlinks in a worksheet. */
const MAX_LINKS = 65530;

/** Counts a link of the sheet; false when Excel would not take it. */
function takeLink(ctx: SheetExportContext) {
  const features = (ctx.post.features ||= {});
  const counts: Record<number, number> = (features["link-count"] ||= {});
  const { id } = ctx.worksheet;
  counts[id] = (counts[id] ?? 0) + 1;
  return counts[id] <= MAX_LINKS;
}

/** The range a spilled formula fills; Excel has no other formula in it. */
function spillRef(ctx: SheetExportContext, cell: any, r: number, c: number) {
  const { spill } = cell;
  if (!spill || spill.blocked) return null;
  const lastRow = Math.min(r + (Number(spill.rs) || 1), MAX_ROW) - 1;
  const lastColumn = Math.min(c + (Number(spill.cs) || 1), MAX_COLUMN) - 1;
  if (!(lastRow >= r && lastColumn >= c)) return null;
  if (lastRow === r && lastColumn === c) return null;
  const meetsDataTable = (ctx.sheet.dataTables ?? []).some(
    ({ range }: any) =>
      range.row[0] <= lastRow &&
      range.row[1] >= r &&
      range.column[0] <= lastColumn &&
      range.column[1] >= c
  );
  if (meetsDataTable) return null;
  for (let row = r; row <= Math.min(lastRow, ctx.data.length - 1); row += 1) {
    const cells = ctx.data[row];
    const end = Math.min(lastColumn, (cells?.length ?? 0) - 1);
    for (let column = c; column <= end; column += 1) {
      const other = cells[column];
      if (other && other !== cell && hasFormula(other)) return null;
    }
  }
  return `${cellAddress(r, c)}:${cellAddress(lastRow, lastColumn)}`;
}

function formulaValue(
  ctx: SheetExportContext,
  cell: any,
  r: number,
  c: number
): Xlsx.FormulaValue | Xlsx.ArrayFormulaValue {
  const { formula, dynamic } = toExcelFormula(xmlText(String(cell.f)));
  let result: any = plainCellValue(cell);
  if (typeof result === "string") result = clampText(result);
  if (result && typeof result === "object" && !("error" in result)) {
    result = undefined;
  }
  const value: any = { formula, result: result ?? undefined };
  const ref = spillRef(ctx, cell, r, c);
  if (ref || dynamic || cell.spill) {
    value.shareType = "array";
    value.ref = ref ?? cellAddress(r, c);
    value.dynamic = true;
  }
  return value;
}

/** Whether a text would become a number, date, boolean or formula if typed. */
function readsAsOther(text: string) {
  if (/^[='+@-]/.test(text)) return true;
  if (
    text.length > 64 ||
    !(/\d/.test(text) || /^(?:true|false|#.*)$/i.test(text))
  )
    return false;
  const type = genarate(text)?.[1].t;
  return type !== "g" && type !== "s";
}

/** The value of a cell with runs; cells sharing their runs share it too. */
function inlineValue(ctx: SheetExportContext, cell: any): Xlsx.CellValue {
  const features = (ctx.post.features ||= {});
  const { byRuns, byText } = (features["inline-values"] ||= {
    byRuns: new WeakMap<object, Xlsx.CellValue>(),
    byText: new Map<string, string>(),
  });
  let value = byRuns.get(cell.ct.s);
  if (value === undefined) {
    const rich = richText(cell);
    if (rich) value = { richText: clampRuns(rich) };
    else {
      const text = inlineText(cell);
      value = byText.get(text);
      if (value === undefined) {
        value = clampText(text.replace(/\r\n/g, "\n"));
        byText.set(text, value);
      }
    }
    byRuns.set(cell.ct.s, value);
  }
  return value;
}

function writeCell(ctx: SheetExportContext, cell: any, r: number, c: number) {
  const { worksheet, sheet } = ctx;
  const target = worksheet.getCell(cellAddress(r, c));

  const font = fontConvert(cell);
  if (font) target.font = font as Xlsx.Font;
  const fill = fillConvert(cell.bg);
  if (fill) target.fill = fill;
  const alignment = alignmentConvert(cell);
  if (alignment) target.alignment = alignment as Xlsx.Alignment;
  const fa = cell.ct?.fa;
  const format = isGeneral(fa) ? null : cellNumberFormat(String(fa));
  if (format) target.numFmt = format;
  const protection = protectionConvert(cell);
  if (protection) target.protection = protection;

  // Merge slaves only carry style.
  const { mc } = cell;
  if (mc && (mc.r !== r || mc.c !== c)) return;

  if (writesFormula(ctx, cell)) {
    target.value = formulaValue(ctx, cell, r, c);
    return;
  }

  const link = sheet.hyperlink?.[`${r}_${c}`];
  const written = link ? excelLink(link, worksheet.name) : null;
  if (written && takeLink(ctx))
    worksheet.addHyperlink({ ref: target.address, ...written });

  if (hasFormula(cell) && isUnparsed(cell)) {
    // what was typed, as the text it is for Excel
    target.value = clampText(String(cell.f));
    target.quotePrefix = true;
    return;
  }

  if (isInlineString(cell)) {
    target.value = inlineValue(ctx, cell);
    return;
  }

  let value = plainCellValue(cell);
  if (
    cell.qp === 1 &&
    typeof cell.v === "string" &&
    !["n", "d", "b", "e"].includes(cell.ct?.t) &&
    typeof value === "string"
  ) {
    if (cell.ct?.fa !== "@" && readsAsOther(value)) target.quotePrefix = true;
  }
  if (value == null && hasFormula(cell)) value = { error: "#REF!" };
  // longer text makes Excel "repair" the file
  if (value != null)
    target.value = typeof value === "string" ? clampText(value) : value;
}

/** Values, formulas, styles and hyperlinks of every cell. */
export function writeCells(ctx: SheetExportContext) {
  const { data } = ctx;
  for (let r = 0; r < Math.min(data.length, MAX_ROW); r += 1) {
    const row = data[r];
    if (!row) continue;
    for (let c = 0; c < Math.min(row.length, MAX_COLUMN); c += 1) {
      const cell = row[c];
      if (cell == null || typeof cell !== "object") continue;
      writeCell(ctx, cell, r, c);
    }
  }
  collectLinksWithoutValue(ctx);
}

const LINKS_FEATURE = "cell-hyperlinks";

type PendingLink = {
  ref: string;
  target: string;
  tooltip?: string;
};

/**
 * Links on formula cells and empty cells have no plain value to attach
 * the link to; they are recorded here and added
 * by the "cell-hyperlinks" zip post-processor.
 */
function collectLinksWithoutValue(ctx: SheetExportContext) {
  const { sheet, data, worksheet, post } = ctx;
  const links = sheet?.hyperlink;
  if (!links) return;
  const pending: PendingLink[] = [];
  Object.keys(links).forEach((key) => {
    const [r, c] = key.split("_").map(Number);
    if (!Number.isInteger(r) || !Number.isInteger(c) || r < 0 || c < 0) return;
    const cell: any = data[r]?.[c];
    if (cell && typeof cell === "object") {
      const { mc } = cell;
      if (mc && (mc.r !== r || mc.c !== c)) return;
      // links of other cells are written with their value
      if (!writesFormula(ctx, cell)) return;
    }
    if (r >= MAX_ROW || c >= MAX_COLUMN) return;
    const link = excelLink(links[key], worksheet.name);
    if (link && takeLink(ctx))
      pending.push({ ref: cellAddress(r, c), ...link });
  });
  if (pending.length === 0) return;
  const features = (post.features ||= {});
  const bySheet = (features[LINKS_FEATURE] ||= {}) as Record<
    number,
    PendingLink[]
  >;
  bySheet[worksheet.id] = pending;
}

const HYPERLINK_REL =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";

/** Zip post-processor: the links collectLinksWithoutValue recorded. */
export async function addCellHyperlinks(ctx: XlsxPostProcessContext) {
  const bySheet: Record<number, PendingLink[]> | undefined =
    ctx.post.features?.[LINKS_FEATURE];
  if (!bySheet) return;
  // one sheet at a time: each adds to its own .rels part
  /* eslint-disable no-await-in-loop */
  for (const [id, links] of Object.entries(bySheet)) {
    const path = `xl/worksheets/sheet${id}.xml`;
    let xml = await ctx.readText(path);
    if (xml == null) continue;
    let items = "";
    for (const link of links) {
      const tip = link.tooltip
        ? ` tooltip="${escapeXmlAttr(link.tooltip)}"`
        : "";
      if (link.target.startsWith("#")) {
        items += `<hyperlink ref="${link.ref}" location="${escapeXmlAttr(
          link.target.slice(1)
        )}"${tip}/>`;
      } else {
        const rid = await ctx.addRelationship(
          path,
          HYPERLINK_REL,
          link.target,
          true
        );
        items += `<hyperlink ref="${link.ref}" r:id="${rid}"${tip}/>`;
      }
    }
    xml = ensureNamespace(xml, "r", REL_NS);
    const existing = findElement(xml, "hyperlinks");
    if (existing) {
      const inner = existing.text.endsWith("/>")
        ? `<hyperlinks>${items}</hyperlinks>`
        : existing.text.replace(
            /<\/hyperlinks>$/,
            () => `${items}</hyperlinks>`
          );
      xml = xml.slice(0, existing.start) + inner + xml.slice(existing.end);
    } else {
      xml = insertWorksheetElement(
        xml,
        "hyperlinks",
        `<hyperlinks>${items}</hyperlinks>`
      );
    }
    ctx.writeText(path, xml);
  }
  /* eslint-enable no-await-in-loop */
}

/**
 * Cell notes (TinySheet comments, `cell.ps`). Notes shown permanently
 * (`isShow`) are made visible by postProcessXlsx.
 */
export function writeNotes(ctx: SheetExportContext) {
  const { data, worksheet, post } = ctx;
  for (let r = 0; r < data.length; r += 1) {
    const row = data[r];
    if (!row) continue;
    for (let c = 0; c < row.length; c += 1) {
      const note = row[c]?.ps;
      // a note without a text is a note too
      if (note?.value == null) continue;
      const text = notePlainText(note.value);
      worksheet.getCell(cellAddress(r, c)).note = text;
      if (note.isShow) {
        const shown = (post.visibleNotes ||= {});
        (shown[worksheet.id] ||= []).push({ r, c });
      }
    }
  }
}
