import { IfortuneSheetborderInfoCellForImp } from "./IFortune";
import { ReadXml, Element, IStyleCollections, getColor } from "./ReadXml";
import { formatValue } from "@lofcz/tinysheet-core";
import { getcellrange, escapeCharacter } from "../common/method";
import { fromExcelFormula } from "../common/formulaText";
import { ST_CellType, borderTypes } from "../common/constant";
import { IattributeList } from "../common/ICommon";
import {
  FortuneSheetborderInfoCellValueStyle,
  FortuneSheetborderInfoCellForImp,
  FortuneSheetborderInfoCellValue,
  FortuneSheetCelldataBase,
  FortuneSheetCelldataValue,
  FortuneSheetCellFormat,
} from "./FortuneBase";
import { childElement, scanElements, ScannedElement } from "./xmlScan";

export type FortuneCellWorkbookInfo = {
  sourceBacked?: boolean;
  /** The workbook uses the 1904 date system (serials are shifted on import). */
  date1904?: boolean;
};

/** Days between the 1900 and 1904 date systems. */
const DATE1904_OFFSET = 1462;

/** Cell font attributes of a rich-text run without properties of its own. */
const INHERITED_RUN_KEYS = ["ff", "fc", "fs", "cl", "un", "bl", "it"];

const dateFormatCache = new Map<string, boolean>();

const calendarFormatCache = new Map<string, boolean>();

/** Whether a number format shows a day, month or year (first section). */
function showsCalendar(fa: string) {
  let shows = calendarFormatCache.get(fa);
  if (shows === undefined) {
    shows = formatHasDate(fa);
    if (calendarFormatCache.size < 10000) calendarFormatCache.set(fa, shows);
  }
  return shows;
}

/** Whether a number format shows a date or time (first section). */
export function isDateFormat(fa: string | null | undefined) {
  if (!fa || /^general$/i.test(fa)) return false;
  let isDate = dateFormatCache.get(fa);
  if (isDate === undefined) {
    isDate = formatHasDate(fa) || formatHasTime(fa);
    if (dateFormatCache.size < 10000) dateFormatCache.set(fa, isDate);
  }
  return isDate;
}

/**
 * Display text of a number. Integers in General format print as they are
 * (the common case, and the slow path of the format engine); everything
 * else goes through core's formatValue.
 */
function displayNumber(format: string, num: number) {
  if (
    Number.isInteger(num) &&
    num > -1e10 &&
    num < 1e10 &&
    (format === "General" || format === "general") &&
    !Object.is(num, -0)
  ) {
    return String(num);
  }
  return formatValue(format, num);
}

function formatHasDate(fa: string) {
  const f = stripFormatLiterals(fa.split(";")[0])
    .toLowerCase()
    .replace(/am\/pm|a\/p/g, "");
  if (/[yd]/.test(f) || /(^|[^a-z])e+([^a-z]|$)/.test(f)) return true;
  const mm = f.replace(/h+[^a-z0-9]*m+/g, "").replace(/m+[^a-z0-9]*s/g, "");
  return /m/.test(mm);
}

function formatHasTime(fa: string) {
  const raw = fa.split(";")[0];
  if (/\[(h+|m+|s+)\]/i.test(raw)) return true;
  const f = stripFormatLiterals(raw).toLowerCase();
  return /[hs]/.test(f) || /am\/pm|a\/p/.test(f);
}

function stripFormatLiterals(fa: string) {
  return fa
    .replace(/"[^"]*"/g, "")
    .replace(/\\./g, "")
    .replace(/_./g, "")
    .replace(/\*./g, "")
    .replace(/\[[^\]]*\]/g, "");
}

/** "AB12" -> { r: 11, c: 27 }, or null. */
export function decodeCellRef(ref: string | undefined) {
  if (!ref) return null;
  let c = 0;
  let i = 0;
  const n = ref.length;
  for (; i < n; i += 1) {
    let ch = ref.charCodeAt(i);
    if (ch === 36) continue; // $
    if (ch >= 97 && ch <= 122) ch -= 32;
    if (ch < 65 || ch > 90) break;
    c = c * 26 + (ch - 64);
  }
  let r = 0;
  let digits = 0;
  for (; i < n; i += 1) {
    const ch = ref.charCodeAt(i);
    if (ch === 36 && digits === 0) continue;
    if (ch < 48 || ch > 57) return null;
    r = r * 10 + (ch - 48);
    digits += 1;
  }
  if (c === 0 || digits === 0 || r === 0) return null;
  return { r: r - 1, c: c - 1 };
}

/**
 * `_xHHHH_` escapes (ST_Xstring): characters XML cannot hold, and _x005F_ for
 * an underscore that would start one. Carriage returns are dropped.
 */
export function decodeCellText(text: string): string {
  if (text == null || text.indexOf("_x") < 0) return text;
  return text.replace(/_x([0-9A-Fa-f]{4})_/g, (_m, hex) => {
    const code = parseInt(hex, 16);
    return code === 13 ? "" : String.fromCharCode(code);
  });
}

/** An xml text: references decoded, CDATA sections as they are. */
function xmlText(xml: string): string {
  let out = "";
  let at = 0;
  let open = xml.indexOf("<![CDATA[");
  while (open >= 0) {
    const close = xml.indexOf("]]>", open);
    if (close < 0) break;
    out += escapeCharacter(xml.slice(at, open)) + xml.slice(open + 9, close);
    at = close + 3;
    open = xml.indexOf("<![CDATA[", at);
  }
  return out + escapeCharacter(xml.slice(at));
}

const ISO_DATE =
  /^(?:(\d{4})-(\d\d)-(\d\d))?(?:T?(\d\d):(\d\d)(?::(\d\d(?:\.\d+)?))?)?(?:Z|([+-])(\d\d):(\d\d))?$/;

/**
 * The serial number of an ISO 8601 date, time or both, as a workbook in the
 * 1900 or the 1904 date system would store it; NaN for anything else. Times
 * without a zone are taken as they stand, not as local ones.
 */
function isoToSerial(text: string, date1904: boolean) {
  const m = ISO_DATE.exec(text.trim());
  if (!m || (m[1] == null && m[4] == null)) return NaN;
  const minutes =
    Number(m[4] ?? 0) * 60 +
    Number(m[5] ?? 0) -
    (m[7] ? Number(`${m[7]}1`) * (Number(m[8]) * 60 + Number(m[9])) : 0);
  const time = (minutes * 60 + Number(m[6] ?? 0)) / 86400;
  if (m[1] == null) return time;
  const day =
    Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])) / 86400000 + 25569;
  if (date1904) return day - DATE1904_OFFSET + time;
  // day 60 is 29 February 1900, which never was
  return (day < 61 ? day - 1 : day) + time;
}

// ---------------------------------------------------------------------------
// Style records, resolved once per `s` index
// ---------------------------------------------------------------------------

type ResolvedStyle = {
  /** Number format code (escaped), when the style sets one. */
  fa?: string;
  /** Cell style properties in the order they are set. */
  props: [string, any][];
  border: {
    l?: FortuneSheetborderInfoCellValueStyle;
    r?: FortuneSheetborderInfoCellValueStyle;
    t?: FortuneSheetborderInfoCellValueStyle;
    b?: FortuneSheetborderInfoCellValueStyle;
    /** The diagonals: from the top left down, from the bottom left up. */
    s?: FortuneSheetborderInfoCellValueStyle;
    u?: FortuneSheetborderInfoCellValueStyle;
  } | null;
  quotePrefix: boolean;
};

const styleCaches = new WeakMap<
  IStyleCollections,
  Map<string, ResolvedStyle>
>();

function borderInfo(
  borders: Element[] | null,
  styles: IStyleCollections
): FortuneSheetborderInfoCellValueStyle {
  if (borders == null) return null;
  const border = borders[0];
  const style: string = border.attributeList.style;
  if (style == null || style == "none") return null;
  const colors = border.getInnerElements("color");
  let colorRet = "#000000";
  if (colors != null) {
    colorRet = getColor(colors[0], styles, "b") ?? "#000000";
  }
  const ret = new FortuneSheetborderInfoCellValueStyle();
  ret.style = borderTypes[style];
  ret.color = colorRet;
  return ret;
}

/** How much of a pattern's area is in its foreground colour, in 128ths. */
const PATTERN_COVERAGE: Record<string, number> = {
  solid: 128,
  darkGray: 96,
  darkTrellis: 96,
  mediumGray: 64,
  darkDown: 64,
  darkGrid: 64,
  darkHorizontal: 64,
  darkUp: 64,
  darkVertical: 64,
  lightGrid: 56,
  lightTrellis: 48,
  lightDown: 32,
  lightGray: 32,
  lightHorizontal: 32,
  lightUp: 32,
  lightVertical: 32,
  gray125: 16,
  gray0625: 8,
};

/** `share` of 128 parts of one #RRGGBB colour, the rest of another. */
function mixColors(front: string, back: string, share: number) {
  const channel = (color: string, i: number) =>
    parseInt(color.slice(i, i + 2), 16);
  return `#${[1, 3, 5]
    .map((i) => {
      const from = channel(back, i);
      const mixed = from + ((channel(front, i) - from) * share) / 128;
      return Math.round(mixed).toString(16).padStart(2, "0").toUpperCase();
    })
    .join("")}`;
}

const isRgb = (color: string | null | undefined) =>
  color != null && /^#[0-9a-f]{6}$/i.test(color);

/**
 * The one colour TinySheet gives a cell for an Excel fill. Patterns and
 * gradients become the mix of their colours, as in LibreOffice (oox
 * Fill::finalizeImport); an automatic colour is black on white.
 */
function backgroundOfFill(
  fill: Element | undefined,
  styles: IStyleCollections
): string | null {
  if (fill == null) return null;
  const patternFills = fill.getInnerElements("patternFill");
  if (patternFills != null) {
    const patternFill = patternFills[0];
    // no pattern, no colour, whatever colours are listed
    const { patternType } = patternFill.attributeList;
    if (patternType == null || patternType == "none") return null;
    const color = (tag: string, automatic: string) => {
      const el = patternFill.getInnerElements(tag)?.[0];
      const value = el && getColor(el, styles);
      return isRgb(value) ? value : automatic;
    };
    const front = color("fgColor", "#000000");
    const share = lookup(PATTERN_COVERAGE, patternType, 128);
    return share === 128
      ? front
      : mixColors(front, color("bgColor", "#FFFFFF"), share);
  }
  const stops = (
    fill.getInnerElements("gradientFill")?.[0].getInnerElements("stop") ?? []
  )
    .map((stop) => ({
      at: Number(stop.attributeList.position) || 0,
      color: getColor(
        stop.getInnerElements("color")?.[0] ?? new Element("<color/>"),
        styles
      ),
    }))
    .filter((stop) => isRgb(stop.color))
    .sort((a, b) => a.at - b.at);
  if (stops.length === 0) return null;
  return mixColors(stops[0].color, (stops[1] ?? stops[0]).color, 64);
}

/** ht values; "general" is no entry: it aligns by the type of the value. */
const HORIZONTAL: Record<string, number> = {
  center: 0,
  centerContinuous: 0,
  left: 1,
  right: 2,
  distributed: 0,
  fill: 1,
  justify: 0,
};

const VERTICAL: Record<string, number> = {
  bottom: 2,
  center: 0,
  distributed: 0,
  justify: 0,
  top: 1,
};

const isTrue = (v: any) => v == "1" || v == "true";
const isFalse = (v: any) => v == "0" || v == "false";

/** Whether a font has `<b/>`, `<i/>` or `<strike/>`; undefined without one. */
function fontFlag(font: Element, tag: string): number | undefined {
  const el = font.getInnerElements(tag)?.[0];
  if (el == null) return undefined;
  const { val } = el.attributeList;
  return val == null || isTrue(val) ? 1 : 0;
}

const UNDERLINES: Record<string, number> = {
  single: 1,
  double: 2,
  singleAccounting: 3,
  doubleAccounting: 4,
};

function fontUnderline(font: Element): number | undefined {
  const el = font.getInnerElements("u")?.[0];
  return el == null
    ? undefined
    : lookup(UNDERLINES, el.attributeList.val ?? "single", 0);
}

const lookup = (map: Record<string, number>, key: string, fallback: number) =>
  Object.prototype.hasOwnProperty.call(map, key) ? map[key] : fallback;

function resolveStyle(s: string, styles: IStyleCollections): ResolvedStyle {
  const cellXfs = styles["cellXfs"] as Element[];
  const cellStyleXfs = styles["cellStyleXfs"] as Element[];
  const fonts = styles["fonts"] as Element[];
  const fills = styles["fills"] as Element[];
  const borders = styles["borders"] as Element[];
  const numfmts = styles["numfmts"] as IattributeList;

  const sNum = parseInt(s);
  const cellXf = cellXfs[sNum] ?? cellXfs[0] ?? new Element("<xf/>");
  const xfId = cellXf.attributeList.xfId;

  let numFmtId, fontId, fillId, borderId;
  let horizontal,
    vertical,
    wrapText,
    textRotation,
    shrinkToFit,
    indent,
    locked,
    formulaHidden;
  // <protection locked=".." hidden=".."/> of a style record
  const readProtection = (xf: Element) => {
    const protection = xf.getInnerElements("protection");
    if (protection == null || protection.length === 0) return;
    const attrs = protection[0].attributeList;
    if (attrs.locked != null) locked = attrs.locked;
    if (attrs.hidden != null) formulaHidden = attrs.hidden;
  };
  const readAlignment = (xf: Element) => {
    const alignment = xf.getInnerElements("alignment");
    if (alignment == null || alignment.length === 0) return;
    const a = alignment[0].attributeList;
    if (a.horizontal != null) horizontal = a.horizontal;
    if (a.vertical != null) vertical = a.vertical;
    if (a.wrapText != null) wrapText = a.wrapText;
    if (a.textRotation != null) textRotation = a.textRotation;
    if (a.shrinkToFit != null) shrinkToFit = a.shrinkToFit;
    if (a.indent != null) indent = a.indent;
  };

  if (xfId != null) {
    const cellStyleXf = cellStyleXfs[parseInt(xfId)] ?? new Element("<xf/>");
    const a = cellStyleXf.attributeList;
    if (!isFalse(a.applyNumberFormat)) numFmtId = a.numFmtId;
    if (!isFalse(a.applyFont)) fontId = a.fontId;
    if (!isFalse(a.applyFill)) fillId = a.fillId;
    if (!isFalse(a.applyBorder)) borderId = a.borderId;
  }

  // The cell's record is what the cell looks like. Its apply* attributes only
  // tell whether a later change of the named style changes it, too
  // ([MS-OI29500], Part 1 Section 18.8.45, xf).
  const x = cellXf.attributeList;
  numFmtId = x.numFmtId ?? numFmtId;
  fontId = x.fontId ?? fontId;
  fillId = x.fillId ?? fillId;
  borderId = x.borderId ?? borderId;
  readAlignment(cellXf);
  readProtection(cellXf);

  const out: ResolvedStyle = {
    props: [],
    border: null,
    quotePrefix: isTrue(x.quotePrefix),
  };
  const set = (key: string, value: any) => out.props.push([key, value]);

  if (numFmtId != undefined) {
    const numf = numfmts[parseInt(numFmtId)];
    out.fa = numf != null ? escapeCharacter(numf) : "General";
  }

  if (fillId != undefined) {
    const bg = backgroundOfFill(fills[parseInt(fillId)], styles);
    if (bg != null) set("bg", bg);
  }

  const font = fontId != undefined ? fonts[parseInt(fontId)] : null;
  if (font != null) {
    const sz = font.getInnerElements("sz");
    const colors = font.getInnerElements("color");
    const family = font.getInnerElements("name");
    if (sz != null && sz.length > 0 && sz[0].attributeList.val != null) {
      set("fs", parseFloat(sz[0].attributeList.val));
    }
    if (colors != null && colors.length > 0) {
      const fc = getColor(colors[0], styles, "t");
      if (fc != null) set("fc", fc);
    }
    if (family != null && family.length > 0) {
      const val = family[0].attributeList.val;
      if (val != null) set("ff", escapeCharacter(val));
    }
    const vertAlign = font.getInnerElements("vertAlign")?.[0].attributeList.val;
    if (vertAlign == "subscript") set("va", 1);
    else if (vertAlign == "superscript") set("va", 2);
    for (const [key, value] of [
      ["bl", fontFlag(font, "b")],
      ["it", fontFlag(font, "i")],
      ["cl", fontFlag(font, "strike")],
      ["un", fontUnderline(font)],
    ] as const) {
      if (value !== undefined) set(key, value);
    }
  }

  const ht = lookup(HORIZONTAL, horizontal, null);
  if (ht != null) set("ht", ht);
  // sometimes the bottom style is lost after setting it in Excel: an
  // unset vertical alignment is bottom
  set("vt", vertical != undefined ? lookup(VERTICAL, vertical, 1) : 2);
  set("tb", isTrue(wrapText) ? "2" : "1");
  if (textRotation != undefined) {
    if (textRotation == "255") {
      set("tr", "3");
    } else {
      set("tr", "0");
      set("rt", parseInt(textRotation));
    }
  }
  if (shrinkToFit != undefined && isTrue(shrinkToFit)) set("sk", 1);
  if (indent != undefined) {
    const level = parseInt(indent, 10);
    if (level > 0) set("ind", Math.min(level, 250));
  }
  // Excel cells are locked unless the style says otherwise
  if (locked != undefined && !isTrue(locked)) set("lo", 0);
  if (formulaHidden != undefined && isTrue(formulaHidden)) set("hi", 1);

  const border = borderId != undefined ? borders[parseInt(borderId)] : null;
  if (border != null) {
    const sides: ResolvedStyle["border"] = {};
    const pick = (tag: string) =>
      borderInfo(border.getInnerElements(tag), styles);
    const start = pick("start");
    const end = pick("end");
    const left = pick("left");
    const right = pick("right");
    const top = pick("top");
    const bottom = pick("bottom");
    if (start?.color != null) sides.l = start;
    if (end?.color != null) sides.r = end;
    if (left?.color != null) sides.l = left;
    if (right?.color != null) sides.r = right;
    if (top?.color != null) sides.t = top;
    if (bottom?.color != null) sides.b = bottom;
    const { diagonalUp, diagonalDown } = border.attributeList;
    const diagonal = isTrue(diagonalUp) || isTrue(diagonalDown);
    const line = diagonal ? pick("diagonal") : null;
    if (line != null && isTrue(diagonalDown)) sides.s = line;
    if (line != null && isTrue(diagonalUp)) sides.u = { ...line };
    if (Object.keys(sides).length) out.border = sides;
  }
  return out;
}

function cachedStyle(s: string, styles: IStyleCollections): ResolvedStyle {
  let cache = styleCaches.get(styles);
  if (!cache) {
    cache = new Map();
    styleCaches.set(styles, cache);
  }
  let style = cache.get(s);
  if (!style) {
    style = resolveStyle(s, styles);
    cache.set(s, style);
  }
  return style;
}

// ---------------------------------------------------------------------------
// Shared strings, parsed once per index
// ---------------------------------------------------------------------------

type ParsedRun = { v?: string; own: Record<string, any> | null };
type ParsedString =
  | { rich: false; text: string }
  | { rich: true; runs: ParsedRun[] };

const stringCaches = new WeakMap<Element[], ParsedString[]>();

function withoutPhoneticRuns(xml: string) {
  let out = "";
  let at = 0;
  let open = xml.indexOf("<rPh");
  while (open >= 0) {
    const close = xml.indexOf("</rPh>", open);
    if (close < 0) break;
    out += xml.slice(at, open);
    at = close + 6;
    open = xml.indexOf("<rPh", at);
  }
  return out + xml.slice(at);
}

function parseStringItem(
  source: Element | string,
  styles: IStyleCollections
): ParsedString {
  const xml = typeof source === "string" ? source : source.elementString;
  if (!/<r(?:\s|>|\/)/.test(xml) && !xml.includes("<rPh")) {
    let text = "";
    scanElements(xml, "t", (item) => {
      text += item.inner ?? "";
    });
    return { rich: false, text: decodeCellText(xmlText(text)) };
  }
  const si =
    typeof source === "string" ? new Element(`<is>${source}</is>`) : source;
  // Phonetic runs (<rPh>) are not part of the text.
  const item =
    si.elementString.indexOf("<rPh") >= 0
      ? new Element(withoutPhoneticRuns(si.elementString))
      : si;
  const rFlag = item.getInnerElements("r");
  if (rFlag == null) {
    const tFlag = item.getInnerElements("t");
    let text = "";
    if (tFlag != null) {
      tFlag.forEach((tt) => {
        text += tt.value;
      });
    }
    return { rich: false, text: decodeCellText(xmlText(text)) };
  }
  const runs = rFlag.map((r) => {
    const run: ParsedRun = { own: null };
    const tFlag = r.getInnerElements("t");
    if (tFlag != null && tFlag.length > 0) {
      run.v = decodeCellText(xmlText(tFlag[0].value)).replace(/\r?\n/g, "\r\n");
    }
    const rPr = r.getInnerElements("rPr");
    if (rPr != null && rPr.length > 0) {
      const frpr = rPr[0];
      const own: Record<string, any> = {};
      const sz = frpr.getInnerElements("sz")?.[0].attributeList.val;
      const rFont = frpr.getInnerElements("rFont")?.[0].attributeList.val;
      const color = frpr.getInnerElements("color")?.[0];
      const vertAlign =
        frpr.getInnerElements("vertAlign")?.[0].attributeList.val;
      const fc = color ? getColor(color, styles, "t") : null;
      if (rFont != null) own.ff = escapeCharacter(rFont);
      if (fc != null) own.fc = fc;
      if (sz != null) own.fs = parseFloat(sz);
      own.cl = fontFlag(frpr, "strike");
      own.un = fontUnderline(frpr);
      own.bl = fontFlag(frpr, "b");
      own.it = fontFlag(frpr, "i");
      if (vertAlign == "subscript") own.va = 1;
      else if (vertAlign == "superscript") own.va = 2;
      run.own = own;
    }
    return run;
  });
  return { rich: true, runs };
}

function sharedString(
  index: number,
  sharedStrings: Element[],
  styles: IStyleCollections
): ParsedString | null {
  let cache = stringCaches.get(sharedStrings);
  if (!cache) {
    cache = new Array(sharedStrings.length);
    stringCaches.set(sharedStrings, cache);
  }
  let parsed = cache[index];
  if (parsed === undefined) {
    const si = sharedStrings[index];
    parsed = si != null ? parseStringItem(si, styles) : null;
    cache[index] = parsed;
  }
  return parsed;
}

/** Put a (shared or inline) string item into a cell value. */
function assignParsedString(cellValue: any, parsed: ParsedString) {
  const ct = cellValue.ct ?? ({} as FortuneSheetCellFormat);
  ct.fa = ct.fa ?? "General";
  cellValue.ct = ct;
  if (!parsed.rich) {
    const { text } = parsed as { rich: false; text: string };
    if (text.indexOf("\n") > -1) {
      const run: any = { v: text.replace(/\r?\n/g, "\r\n") };
      for (const key of INHERITED_RUN_KEYS) {
        if (cellValue[key] != null) run[key] = cellValue[key];
      }
      ct.t = "inlineStr";
      ct.s = [run];
    } else {
      cellValue.v = text;
      cellValue.m = text;
      ct.t = ct.fa === "@" ? "s" : "g";
      // Keep numeric-looking text as text when edited.
      cellValue.qp = 1;
    }
    return;
  }
  ct.t = "inlineStr";
  ct.s = (parsed as { runs: ParsedRun[] }).runs.map((run) => {
    const out: any = {};
    if (run.v !== undefined) out.v = run.v;
    if (run.own) {
      // a run with properties is complete: what it leaves out is not set
      for (const key of ["ff", "fs"]) {
        if (cellValue[key] != null) out[key] = cellValue[key];
      }
      for (const key of Object.keys(run.own)) {
        if (run.own[key] != null) out[key] = run.own[key];
      }
    } else {
      for (const key of INHERITED_RUN_KEYS) {
        if (cellValue[key] != null) out[key] = cellValue[key];
      }
    }
    return out;
  });
}

/** A `<c>` element as read by the fast sheet scanner. */
export type RawCell = ScannedElement;

export class FortuneSheetCelldata extends FortuneSheetCelldataBase {
  _borderObject: IfortuneSheetborderInfoCellForImp;
  _fomulaRef: string;
  _formulaSi: string;
  _formulaType: string;
  /** `ref` of an array formula master (`<f t="array" ref=...>`). */
  _arrayRef: string;
  /** The array formula carries dynamic-array cell metadata (`cm`). */
  _dynamicArray: boolean;

  /**
   * @param cell The `<c>` element (a ReadXml Element or a scanned cell).
   * @param position Used when the cell has no (valid) `r` attribute.
   */
  constructor(
    cell: Element | RawCell,
    styles: IStyleCollections,
    sharedStrings: Element[],
    _mergeCells?: Element[],
    _sheetFile?: string,
    _readXml?: ReadXml,
    workbookInfo: FortuneCellWorkbookInfo = {},
    position?: { r: number; c: number }
  ) {
    super();
    let attrs: IattributeList;
    let inner: string | null;
    if (cell instanceof Element) {
      attrs = cell.attributeList;
      inner = cell.elementString.endsWith("/>") ? null : cell.value;
    } else {
      attrs = cell.attrs;
      inner = cell.inner;
    }
    const ref = decodeCellRef(attrs.r) ??
      (attrs.r != null ? toPosition(getcellrange(attrs.r)) : null) ??
      position ?? { r: 0, c: 0 };
    this.r = ref.r;
    this.c = ref.c;
    this.v = this.generateValue(
      attrs,
      inner,
      styles,
      sharedStrings,
      workbookInfo
    );
  }

  private generateValue(
    attrs: IattributeList,
    inner: string | null,
    styles: IStyleCollections,
    sharedStrings: Element[],
    workbookInfo: FortuneCellWorkbookInfo
  ) {
    const t = attrs.t;
    const cellValue = {} as FortuneSheetCelldataValue;
    const v = inner ? childElement(inner, "v") : null;
    const f = inner ? childElement(inner, "f") : null;

    if (f != null) {
      const ft = f.attrs.t;
      if (ft == "shared") {
        this._fomulaRef = f.attrs.ref;
        this._formulaType = ft;
        this._formulaSi = f.attrs.si;
      } else if (ft == "array" && f.attrs.ref != null) {
        this._formulaType = ft;
        this._arrayRef = f.attrs.ref;
        this._dynamicArray = attrs.cm != null;
      }
      if (f.inner != null && f.inner.length > 0) {
        cellValue.f = fromExcelFormula(escapeCharacter(f.inner));
      }
    }

    const style = cachedStyle(attrs.s ?? "0", styles);
    if (style.fa !== undefined) {
      const cellFormat = {} as FortuneSheetCellFormat;
      cellFormat.fa = style.fa;
      cellValue.ct = cellFormat;
    }
    const target = cellValue as any;
    for (let i = 0; i < style.props.length; i += 1) {
      target[style.props[i][0]] = style.props[i][1];
    }
    if (style.border && workbookInfo.sourceBacked) {
      // Source cells are immutable until a copy-on-write edit. Retain one
      // frozen border per style instead of allocating its edges per cell.
      if (!Object.isFrozen(style.border)) {
        for (const edge of Object.values(style.border)) Object.freeze(edge);
        Object.freeze(style.border);
      }
      target.sourceBorder = style.border;
    } else if (style.border) {
      const borderObject = new FortuneSheetborderInfoCellForImp();
      borderObject.rangeType = "cell";
      const value = new FortuneSheetborderInfoCellValue();
      value.row_index = this.r;
      value.col_index = this.c;
      Object.assign(value, style.border);
      borderObject.value = value;
      this._borderObject = borderObject;
    }

    this.assignValue(
      cellValue,
      t,
      v,
      inner,
      styles,
      sharedStrings,
      workbookInfo
    );

    if (style.quotePrefix) cellValue.qp = 1;
    return cellValue;
  }

  /** Cell value (v / m / ct) from the cell's type and `<v>` / `<is>`. */
  private assignValue(
    cellValue: FortuneSheetCelldataValue,
    t: string,
    v: ScannedElement | null,
    inner: string | null,
    styles: IStyleCollections,
    sharedStrings: Element[],
    workbookInfo: FortuneCellWorkbookInfo
  ) {
    const fa = cellValue.ct?.fa;
    const setType = (type: string, format?: string) => {
      const ct = cellValue.ct ?? ({} as FortuneSheetCellFormat);
      ct.fa = format ?? ct.fa ?? "General";
      ct.t = type;
      cellValue.ct = ct;
    };

    if (t == ST_CellType["SharedString"]) {
      if (v == null) return;
      const parsed = sharedString(parseInt(v.inner), sharedStrings, styles);
      if (parsed != null) assignParsedString(cellValue, parsed);
      return;
    }

    if (t == ST_CellType["InlineString"]) {
      const is = inner ? childElement(inner, "is") : null;
      if (is != null) {
        assignParsedString(cellValue, parseStringItem(is.inner ?? "", styles));
      }
      return;
    }

    const raw = v == null ? null : xmlText(v.inner ?? "");

    // No value; generators (openpyxl/XlsxWriter) also often emit `<v></v>`
    // for formulas that were never calculated: leave `v` unset so the
    // formula is evaluated.
    if (raw == null || (raw === "" && cellValue.f != null)) {
      if (cellValue.ct != null && cellValue.ct.t == null) cellValue.ct.t = "n";
      return;
    }

    if (t == ST_CellType["Boolean"]) {
      const b = raw === "1" || raw.toUpperCase() === "TRUE";
      cellValue.v = b as any;
      cellValue.m = b ? "TRUE" : "FALSE";
      setType("b");
      return;
    }
    if (t == ST_CellType["Error"]) {
      cellValue.v = raw;
      cellValue.m = raw;
      setType("e");
      return;
    }
    if (t == ST_CellType["String"]) {
      const text = decodeCellText(raw);
      cellValue.v = text;
      cellValue.m = text;
      setType(fa === "@" ? "s" : "g");
      return;
    }

    // Numbers (t="n" or no type) and ISO dates (t="d").
    let num = /^\s*0[xob]/i.test(raw) ? NaN : Number(raw);
    if (t == ST_CellType["Date"] && isNaN(num)) {
      num = isoToSerial(raw, !!workbookInfo.date1904);
    }
    if (raw.trim() === "" || !isFinite(num)) {
      cellValue.v = raw;
      setType("g");
      return;
    }
    const format = fa ?? "General";
    const isDate = isDateFormat(format);
    // a time or a duration is the same number in both date systems
    if (isDate && workbookInfo.date1904 && showsCalendar(format)) {
      num += DATE1904_OFFSET;
    }
    cellValue.v = num as any;
    cellValue.m = displayNumber(format, num);
    setType(isDate ? "d" : "n", format);
  }
}

function toPosition(range: any): { r: number; c: number } | null {
  if (!range) return null;
  const r = range.row?.[0];
  const c = range.column?.[0];
  return Number.isInteger(r) && Number.isInteger(c) && r >= 0 && c >= 0
    ? { r, c }
    : null;
}
