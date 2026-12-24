/**
 * Fast, allocation-light scanning of the hot xlsx parts.
 *
 * The generic reader (ReadXml / Element) builds regular expressions and
 * element objects for every match; for `<sheetData>` with 100k+ cells that
 * dominates import time. These helpers walk the text with indexOf instead:
 * rows and cells are reported with their attributes and inner XML, and the
 * few children a cell has (`<v>`, `<f>`, `<is>`) are cut out directly.
 *
 * Parts pass through `normalizePart` first: comments, CDATA sections and
 * unusual namespace prefixes are gone before any reader sees them.
 *
 * The other parts are read with `xmlElements` / `xmlTags` (below), which
 * also only move forward: the parts are untrusted, so the time must stay
 * linear in their length, well-formed or not.
 */
import { IattributeList } from "../common/ICommon";

const isSpace = (ch: number) => ch === 32 || ch === 9 || ch === 10 || ch === 13;

/**
 * Attributes of a start tag's attribute text (`r="A1" s="3"`; values raw,
 * still XML-escaped). Hand-rolled: this runs for every cell and row.
 */
export function parseAttributes(text: string): IattributeList {
  const attrs: IattributeList = {};
  const n = text.length;
  let i = 0;
  while (i < n) {
    while (i < n && isSpace(text.charCodeAt(i))) i += 1;
    const nameStart = i;
    while (i < n) {
      const ch = text.charCodeAt(i);
      if (ch === 61 || isSpace(ch) || ch === 47 || ch === 62) break;
      i += 1;
    }
    if (i === nameStart) {
      i += 1;
      continue;
    }
    const name = text.slice(nameStart, i);
    while (i < n && isSpace(text.charCodeAt(i))) i += 1;
    if (text.charCodeAt(i) !== 61) continue; // no value
    i += 1;
    while (i < n && isSpace(text.charCodeAt(i))) i += 1;
    const quote = text.charCodeAt(i);
    if (quote !== 34 && quote !== 39) continue;
    const end = text.indexOf(quote === 34 ? '"' : "'", i + 1);
    if (end < 0) break;
    attrs[name] = text.slice(i + 1, end);
    i = end + 1;
  }
  return attrs;
}

const NO_ATTRIBUTES: IattributeList = Object.freeze({}) as IattributeList;

/** Index just past the `>` closing the start tag at `start` (quote-aware). */
function tagEnd(xml: string, start: number): number {
  let quote = 0;
  for (let i = start; i < xml.length; i += 1) {
    const ch = xml.charCodeAt(i);
    if (quote) {
      if (ch === quote) quote = 0;
    } else if (ch === 34 || ch === 39) {
      quote = ch;
    } else if (ch === 62) {
      return i + 1;
    }
  }
  return -1;
}

/** Whether `xml[i]` ends a tag name (space, `>`, `/`). */
function nameEnds(xml: string, i: number) {
  const ch = xml.charCodeAt(i);
  return (
    ch === 32 || ch === 62 || ch === 47 || ch === 9 || ch === 10 || ch === 13
  );
}

/** Whether a character cannot belong to a namespace prefix. */
const endsPrefix = (ch: number) =>
  ch === 60 || ch === 62 || ch === 47 || ch === 58 || isSpace(ch);

/** Position of the next `<name` start tag (not `<nameLonger`) from `from`. */
function nextStartTag(xml: string, name: string, from: number, until: number) {
  const open = `<${name}`;
  let i = xml.indexOf(open, from);
  while (i >= 0 && i < until) {
    if (nameEnds(xml, i + open.length)) return i;
    i = xml.indexOf(open, i + open.length);
  }
  return -1;
}

/** Start of the next `</name>` (or `</name >`) from `from`, or -1. */
function nextEndTag(xml: string, name: string, from: number) {
  const close = `</${name}`;
  let at = xml.indexOf(close, from);
  while (at >= 0) {
    let end = at + close.length;
    while (isSpace(xml.charCodeAt(end))) end += 1;
    if (xml.charCodeAt(end) === 62) return at;
    at = xml.indexOf(close, end);
  }
  return -1;
}

export type ScannedElement = {
  /** Attributes of the start tag. */
  attrs: IattributeList;
  /** Inner XML, or null for an empty element (`<c r="A1"/>`). */
  inner: string | null;
};

/**
 * Call `fn` for every `<name>` element directly inside `xml[from, until)`
 * (elements of that name are assumed not to nest).
 */
export function scanElements(
  xml: string,
  name: string,
  fn: (el: ScannedElement) => void,
  from = 0,
  until = xml.length
) {
  let i = nextStartTag(xml, name, from, until);
  while (i >= 0) {
    const end = tagEnd(xml, i);
    if (end < 0 || end > until) return;
    const selfClosing = xml.charCodeAt(end - 2) === 47;
    const attrs = parseAttributes(
      xml.slice(i + name.length + 1, selfClosing ? end - 2 : end - 1)
    );
    if (selfClosing) {
      fn({ attrs, inner: null });
      i = nextStartTag(xml, name, end, until);
    } else {
      const close = nextEndTag(xml, name, end);
      const closed = close >= 0 && close <= until;
      fn({ attrs, inner: xml.slice(end, closed ? close : until) });
      i = closed ? nextStartTag(xml, name, close + name.length + 3, until) : -1;
    }
  }
}

/** Bounds of the content of the first `<name>` element, or null. */
export function elementContent(xml: string, name: string) {
  const start = nextStartTag(xml, name, 0, xml.length);
  if (start < 0) return null;
  const end = tagEnd(xml, start);
  if (end < 0 || xml.charCodeAt(end - 2) === 47) return null;
  const close = nextEndTag(xml, name, end);
  return { from: end, until: close < 0 ? xml.length : close };
}

/** Rows of a worksheet's `<sheetData>`. */
export function scanRows(xml: string, fn: (row: ScannedElement) => void) {
  const data = elementContent(xml, "sheetData");
  if (!data) return;
  scanElements(xml, "row", fn, data.from, data.until);
}

/**
 * The first `<name>` child of a cell: its attributes and text, or null.
 * (`<v>`, `<f>` and `<is>` never nest inside themselves.)
 */
export function childElement(inner: string, name: string): ScannedElement {
  const at = nextStartTag(inner, name, 0, inner.length);
  if (at < 0) return null;
  const end = tagEnd(inner, at);
  if (end < 0) return null;
  const selfClosing = inner.charCodeAt(end - 2) === 47;
  const attrs =
    end - at > name.length + 2
      ? parseAttributes(
          inner.slice(at + name.length + 1, selfClosing ? end - 2 : end - 1)
        )
      : NO_ATTRIBUTES;
  if (selfClosing) return { attrs, inner: "" };
  const close = nextEndTag(inner, name, end);
  return { attrs, inner: inner.slice(end, close < 0 ? inner.length : close) };
}

// ---------------------------------------------------------------------------
// Text
// ---------------------------------------------------------------------------

const ENTITIES: Record<string, string> = {
  amp: "&",
  lt: "<",
  gt: ">",
  quot: '"',
  apos: "'",
};

/** Entity and character references; unknown or impossible ones stay as text. */
export function decodeXmlEntities(value: string) {
  if (value.indexOf("&") < 0) return value;
  return value.replace(/&(#x[0-9a-f]+|#\d+|\w+);/gi, (whole, ref: string) => {
    if (ref[0] !== "#") {
      return Object.prototype.hasOwnProperty.call(ENTITIES, ref)
        ? ENTITIES[ref]
        : whole;
    }
    const hex = ref[1] === "x" || ref[1] === "X";
    const code = parseInt(ref.slice(hex ? 2 : 1), hex ? 16 : 10);
    return code <= 0x10ffff ? String.fromCodePoint(code) : whole;
  });
}

/**
 * Text of an ST_Xstring (ECMA-376, SpreadsheetML simple types): `_xHHHH_`
 * stands for the character U+HHHH. Carriage returns are dropped, as in cell
 * text: line breaks are "\n" in the model.
 */
export function decodeXstring(value: string) {
  return value
    .replace(/_x([0-9a-f]{4})_/gi, (_whole, hex: string) =>
      String.fromCharCode(parseInt(hex, 16))
    )
    .replace(/\r/g, "");
}

/** xsd:boolean */
export const isXmlTrue = (value: string | undefined) =>
  value === "1" || value === "true";
export const isXmlFalse = (value: string | undefined) =>
  value === "0" || value === "false";

// ---------------------------------------------------------------------------
// Elements by local name
// ---------------------------------------------------------------------------

/** Attributes by their written name, values decoded. */
export type XmlAttributes = Record<string, string>;

export type XmlTag = {
  /** Local name. */
  name: string;
  attrs: XmlAttributes;
};

export type XmlElement = XmlTag & {
  /** XML between the start and the end tag ("" for an empty element). */
  inner: string;
};

/**
 * Finds the end of start tags. The returned function gives the index just
 * past the ">" of the tag at `start`, the index of the "<" that interrupts a
 * malformed tag, or -1 when no tag ends any more. A quote that never closes
 * is met once; from then on quotes are ignored, so the time stays linear.
 */
export function startTagEnds(xml: string) {
  let quotes = true;
  return (start: number) => {
    if (quotes) {
      let quote = 0;
      for (let i = start + 1; i < xml.length; i += 1) {
        const ch = xml.charCodeAt(i);
        if (quote) {
          if (ch === quote) quote = 0;
        } else if (ch === 34 || ch === 39) {
          quote = ch;
        } else if (ch === 62) {
          return i + 1;
        } else if (ch === 60) {
          return i;
        }
      }
      if (!quote) return -1;
      quotes = false;
    }
    const close = xml.indexOf(">", start);
    return close < 0 ? -1 : close + 1;
  };
}

type TagMark = {
  close: boolean;
  /** Name without the prefix. */
  name: string;
  start: number;
  /** Just past the name. */
  nameEnd: number;
};

const tagPatterns = new Map<string, RegExp>();

/**
 * Finds the start and end tags named `names` ("a|b" for alternatives),
 * `prefixed` with any prefix: the returned function gives the next one from an
 * index. A single name is searched as such: most parts are read for elements
 * they do not have, and that search is far faster than a pattern.
 */
function tagFinder(xml: string, names: string, prefixed: boolean) {
  if (!names.includes("|")) {
    return (from: number): TagMark | null => {
      let at = xml.indexOf(names, from);
      for (; at >= 0; at = xml.indexOf(names, at + 1)) {
        const nameEnd = at + names.length;
        if (!nameEnds(xml, nameEnd)) continue;
        let i = at - 1;
        if (prefixed && xml.charCodeAt(i) === 58) {
          do i -= 1;
          while (i >= 0 && !endsPrefix(xml.charCodeAt(i)));
          if (i === at - 2) continue;
        }
        const close = xml.charCodeAt(i) === 47;
        if (close) i -= 1;
        if (xml.charCodeAt(i) === 60) {
          return { close, name: names, start: i, nameEnd };
        }
      }
      return null;
    };
  }
  const key = `${prefixed ? "*" : ""}${names}`;
  let re = tagPatterns.get(key);
  if (!re) {
    const prefix = prefixed ? "(?:[^\\s<>/:]+:)?" : "";
    re = new RegExp(`<(/?)${prefix}(${names})(?=[\\s/>])`, "g");
    tagPatterns.set(key, re);
  }
  return (from: number): TagMark | null => {
    re.lastIndex = from;
    const m = re.exec(xml);
    return (
      m && {
        close: m[1] !== "",
        name: m[2],
        start: m.index,
        nameEnd: re.lastIndex,
      }
    );
  };
}

export type ElementSpan = {
  /** Local name (without `prefixed`: the name as written). */
  name: string;
  start: number;
  /** Just past the start tag's name. */
  nameEnd: number;
  /** Just past the start tag. */
  openEnd: number;
  /** Start of the end tag (`openEnd` for an empty element). */
  closeStart: number;
  end: number;
};

/**
 * The outermost complete elements named `names` ("a|b" for alternatives), in
 * document order. An element that never closes is skipped, the complete ones
 * inside it are not.
 */
export function elementSpans(
  xml: string,
  names: string,
  { prefixed = true, first = false } = {}
): ElementSpan[] {
  const out: ElementSpan[] = [];
  const open: { span: ElementSpan; written: string; mark: number }[] = [];
  const openCount = new Map<string, number>();
  const tagEnd = startTagEnds(xml);
  const next = tagFinder(xml, names, prefixed);
  let end = 0;
  for (let tag = next(0); tag; tag = next(end)) {
    end = tagEnd(tag.start);
    if (end < 0) break;
    if (xml.charCodeAt(end - 1) !== 62) continue;
    const written = xml.slice(tag.start + (tag.close ? 2 : 1), tag.nameEnd);
    if (!tag.close) {
      const span: ElementSpan = {
        name: tag.name,
        start: tag.start,
        nameEnd: tag.nameEnd,
        openEnd: end,
        closeStart: end,
        end,
      };
      if (xml.charCodeAt(end - 2) === 47) {
        out.push(span);
      } else {
        open.push({ span, written, mark: out.length });
        openCount.set(written, (openCount.get(written) ?? 0) + 1);
      }
    } else if (openCount.get(written)) {
      let entry = open.pop();
      while (entry.written !== written) {
        openCount.set(entry.written, openCount.get(entry.written) - 1);
        entry = open.pop();
      }
      openCount.set(written, openCount.get(written) - 1);
      entry.span.closeStart = tag.start;
      entry.span.end = end;
      out.length = entry.mark;
      out.push(entry.span);
    }
    if (first && out.length > 0 && open.length === 0) break;
  }
  return out;
}

function decodedAttributes(text: string): XmlAttributes {
  const attrs = parseAttributes(text) as XmlAttributes;
  Object.keys(attrs).forEach((name) => {
    attrs[name] = decodeXmlEntities(attrs[name]);
  });
  return attrs;
}

const toElement = (xml: string, span: ElementSpan): XmlElement => ({
  name: span.name,
  attrs: decodedAttributes(xml.slice(span.nameEnd, span.openEnd - 1)),
  inner: xml.slice(span.openEnd, span.closeStart),
});

/** The outermost elements with local name `names` ("a|b"), any prefix. */
export function xmlElements(xml: string, names: string): XmlElement[] {
  return elementSpans(xml, names).map((span) => toElement(xml, span));
}

/** The first of `xmlElements`. */
export function xmlElement(xml: string, names: string): XmlElement | undefined {
  const [span] = elementSpans(xml, names, { first: true });
  return span && toElement(xml, span);
}

/** Decoded text of the first element named `names`, or null. */
export function xmlText(xml: string, names: string): string | null {
  const element = xmlElement(xml, names);
  return element ? decodeXmlEntities(element.inner) : null;
}

/** Every start tag with local name `names` ("a|b"), nested ones included. */
export function xmlTags(xml: string, names: string, limit = Infinity) {
  const out: XmlTag[] = [];
  const tagEnd = startTagEnds(xml);
  const next = tagFinder(xml, names, true);
  let end = 0;
  for (let tag = next(0); tag && out.length < limit; tag = next(end)) {
    if (tag.close) {
      end = tag.nameEnd;
      continue;
    }
    end = tagEnd(tag.start);
    if (end < 0) break;
    if (xml.charCodeAt(end - 1) !== 62) continue;
    out.push({
      name: tag.name,
      attrs: decodedAttributes(xml.slice(tag.nameEnd, end - 1)),
    });
  }
  return out;
}

/** Attributes of the first start tag with local name `names`. */
export function xmlTag(xml: string, names: string): XmlAttributes | undefined {
  return xmlTags(xml, names, 1)[0]?.attrs;
}

// ---------------------------------------------------------------------------
// Parts
// ---------------------------------------------------------------------------

/**
 * The prefixes the readers expect ("" for none). A prefix is only a local
 * alias of its namespace: Python's ElementTree, for one, writes `ns0:`,
 * `ns1:`, ... for every namespace.
 */
const READER_PREFIXES: Record<string, string> = {
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main": "",
  "http://purl.oclc.org/ooxml/spreadsheetml/main": "",
  "http://schemas.openxmlformats.org/package/2006/relationships": "",
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships": "r",
  "http://purl.oclc.org/ooxml/officeDocument/relationships": "r",
  "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing": "xdr",
  "http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing": "xdr",
  "http://schemas.openxmlformats.org/drawingml/2006/main": "a",
  "http://purl.oclc.org/ooxml/drawingml/main": "a",
  "http://schemas.openxmlformats.org/drawingml/2006/chart": "c",
  "http://purl.oclc.org/ooxml/drawingml/chart": "c",
  "http://schemas.microsoft.com/office/drawing/2014/chartex": "cx",
  "http://schemas.openxmlformats.org/markup-compatibility/2006": "mc",
  "http://schemas.openxmlformats.org/package/2006/metadata/core-properties":
    "cp",
  "http://purl.org/dc/elements/1.1/": "dc",
  "http://purl.org/dc/terms/": "dcterms",
  "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main": "x14",
  "http://schemas.microsoft.com/office/excel/2006/main": "xm",
  "urn:schemas-microsoft-com:vml": "v",
  "urn:schemas-microsoft-com:office:excel": "x",
};

/** Whether "<" followed by `ch` occurs; `ch` is far rarer than "<". */
function hasMarkup(xml: string, ch: string, from: number) {
  let at = xml.indexOf(ch, from);
  while (at >= 0 && xml.charCodeAt(at - 1) !== 60) at = xml.indexOf(ch, at + 1);
  return at >= 0;
}

/** Comments and instructions removed, CDATA sections turned into plain text. */
export function stripXmlSections(xml: string): string {
  // the XML declaration in front stays
  const from = xml.startsWith("<?") ? 2 : 0;
  if (!hasMarkup(xml, "!", 0) && !hasMarkup(xml, "?", from)) return xml;
  const opening = /<(?:!--|!\[CDATA\[|\?)/g;
  opening.lastIndex = from;
  let out = "";
  let at = 0;
  for (let m = opening.exec(xml); m; m = opening.exec(xml)) {
    const inner = opening.lastIndex;
    const close = m[0] === "<?" ? "?>" : m[0] === "<!--" ? "-->" : "]]>";
    const end = xml.indexOf(close, inner);
    // One that never closes: the rest is not well-formed, and is left as is.
    if (end < 0) break;
    out += xml.slice(at, m.index);
    if (close === "]]>") {
      out += xml.slice(inner, end).replace(/&/g, "&amp;").replace(/</g, "&lt;");
    }
    at = end + close.length;
    opening.lastIndex = at;
  }
  return at === 0 ? xml : out + xml.slice(at);
}

/** Prefixes to rewrite (written -> expected) for the namespaces of a part. */
function unusualPrefixes(xml: string) {
  const bound = new Map<string, string | null>();
  const declaration = /xmlns:([^\s=<>"'/:]+)\s*=\s*(?:"([^"<]*)"|'([^'<]*)')/y;
  for (
    let at = xml.indexOf("xmlns:");
    at >= 0;
    at = xml.indexOf("xmlns:", at + 6)
  ) {
    declaration.lastIndex = at;
    const m = declaration.exec(xml);
    if (m) {
      const uri = m[2] ?? m[3];
      const known = bound.get(m[1]);
      // null: bound to several namespaces, so it cannot be renamed as a whole
      bound.set(m[1], known === undefined || known === uri ? uri : null);
    }
  }
  const out = new Map<string, string>();
  if (bound.size === 0) return out;
  const tagEnd = startTagEnds(xml);
  const root = /<([^\s<>/:?!]+):[^\s<>/:]+(?=[\s/>])/.exec(
    xml.slice(0, Math.max(0, tagEnd(xml.search(/<[^?!]/))))
  )?.[1];
  bound.forEach((uri, prefix) => {
    const expected = uri == null ? undefined : READER_PREFIXES[uri];
    if (expected === undefined || expected === prefix) return;
    if (
      expected === "" ? prefix !== root : (bound.get(expected) ?? uri) !== uri
    )
      return;
    out.set(prefix, expected);
  });
  return out;
}

/** Whether an attribute value of the part is written in single quotes. */
function hasSingleQuotes(xml: string) {
  // everything before `outside` was found to be no tag
  let outside = 0;
  for (
    let quote = xml.indexOf("='");
    quote >= 0;
    quote = xml.indexOf("='", quote + 2)
  ) {
    let i = quote;
    while (i > outside) {
      const ch = xml.charCodeAt(i - 1);
      if (isSpace(ch) || ch === 34 || ch === 39 || ch === 60 || ch === 62) {
        break;
      }
      i -= 1;
    }
    // a name behind a space: an attribute, or text that looks like one
    if (i > outside && i < quote && isSpace(xml.charCodeAt(i - 1))) {
      while (i > outside) {
        i -= 1;
        const ch = xml.charCodeAt(i);
        if (ch === 60) return true;
        if (ch === 62) break;
      }
      outside = quote;
    }
  }
  return false;
}

/** The part with every attribute value in double quotes. */
function withDoubleQuotes(xml: string) {
  const tagEnd = startTagEnds(xml);
  let out = "";
  let at = 0;
  for (let start = xml.indexOf("<"); start >= 0;) {
    const end = tagEnd(start);
    if (end < 0) break;
    out +=
      xml.slice(at, start) +
      xml
        .slice(start, end)
        .replace(/"[^"]*"|'([^']*)'/g, (whole, single: string | undefined) =>
          single === undefined
            ? whole
            : `"${single.replace(/"/g, "&quot;").replace(/>/g, "&gt;")}"`
        );
    at = end;
    start = xml.indexOf("<", end);
  }
  return out + xml.slice(at);
}

/**
 * A part as the readers expect it: no comments, instructions or CDATA
 * sections, attribute values in double quotes, SpreadsheetML names without a
 * prefix and the usual prefixes for the other namespaces.
 */
export function normalizePart(part: string): string {
  if (typeof part !== "string") return part;
  let xml = stripXmlSections(part);
  // tags cut off at the end of the part never close: they are no elements
  const lastEnd = xml.lastIndexOf(">");
  if (xml.lastIndexOf("<") > lastEnd) xml = xml.slice(0, lastEnd + 1);
  if (hasSingleQuotes(xml)) xml = withDoubleQuotes(xml);
  const prefixes = unusualPrefixes(xml);
  if (prefixes.size === 0) return xml;
  const rename = (written: string, prefix: string) => {
    const expected = prefixes.get(prefix);
    if (expected === undefined) return written;
    return expected === "" ? "" : `${expected}:`;
  };
  const tagEnd = startTagEnds(xml);
  let out = "";
  let at = 0;
  for (let start = xml.indexOf("<"); start >= 0;) {
    const end = tagEnd(start);
    if (end < 0) break;
    // quoted values are matched first, so names inside them are not touched
    const tag = xml
      .slice(start, end)
      .replace(
        /"[^"]*"|'[^']*'|(\sxmlns):([^\s=<>"'/:]+)|([<\s]|<\/)([^\s=<>"'/:]+):/g,
        (whole, xmlns, declared, before, prefix) => {
          if (xmlns) {
            const expected = prefixes.get(declared);
            if (expected === undefined) return whole;
            return expected === "" ? xmlns : `${xmlns}:${expected}`;
          }
          return before ? before + rename(`${prefix}:`, prefix) : whole;
        }
      );
    out += xml.slice(at, start) + tag;
    at = end;
    start = xml.indexOf("<", end);
  }
  return out + xml.slice(at);
}
