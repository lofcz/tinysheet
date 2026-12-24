import {
  decodeXmlEntities,
  parseAttributes,
  startTagEnds,
  stripXmlSections,
} from "../ToFortuneSheet/xmlScan";
import { xmlText } from "../ToExcel/xlsxParts";

/**
 * Minimal XML tree parser for DrawingML chart parts. Namespace prefixes are
 * dropped (`c:barChart` and a default-namespace `barChart` both become
 * `barChart`), which is what chart readers want: Excel and openpyxl disagree
 * on prefixes.
 */
export type XmlNode = {
  name: string;
  attrs: Record<string, string>;
  children: XmlNode[];
  text: string;
};

export { decodeXmlEntities };

/**
 * Elements nested deeper are left out: readers walk the tree recursively,
 * and no valid drawing comes close (MSXML 6 has the same default limit).
 */
const MAX_DEPTH = 256;

function localName(name: string) {
  const i = name.indexOf(":");
  return i >= 0 ? name.slice(i + 1) : name;
}

function localAttributes(source: string) {
  const written = parseAttributes(source);
  const attrs: Record<string, string> = {};
  Object.keys(written).forEach((name) => {
    const local = localName(name);
    // `id` and `r:id` on one element: the unprefixed one keeps the name
    if (local === name || written[local] === undefined) {
      attrs[local] = decodeXmlEntities(written[name]);
    }
  });
  return attrs;
}

/**
 * Reads untrusted workbook parts, so every step moves forward only: the time
 * is linear in the length of the part, well-formed or not.
 */
export function parseXml(xml: string): XmlNode {
  const root: XmlNode = { name: "#root", attrs: {}, children: [], text: "" };
  const stack: XmlNode[] = [root];
  /** Open elements below MAX_DEPTH. */
  let tooDeep = 0;
  const source = stripXmlSections(xml);
  const tagEnd = startTagEnds(source);
  const tagName = /(\/?)([^\s/<>]+)/y;
  const addText = (from: number, to: number) => {
    if (tooDeep === 0 && to > from) {
      stack[stack.length - 1].text += decodeXmlEntities(source.slice(from, to));
    }
  };
  let at = 0;
  while (at < source.length) {
    const start = source.indexOf("<", at);
    const end = start < 0 ? -1 : tagEnd(start);
    if (end < 0) {
      // no tag ends any more: what is left is text
      addText(at, start < 0 ? source.length : start);
      break;
    }
    addText(at, start);
    at = end;
    tagName.lastIndex = start + 1;
    const m = tagName.exec(source);
    if (source.charCodeAt(end - 1) !== 62 || !m || tagName.lastIndex >= end) {
      addText(start + 1, end); // a stray "<"
      continue;
    }
    if (m[1]) {
      if (tooDeep > 0) tooDeep -= 1;
      else if (stack.length > 1) stack.pop();
      continue;
    }
    const selfClosing = source.charCodeAt(end - 2) === 47;
    if (tooDeep > 0 || stack.length > MAX_DEPTH) {
      if (!selfClosing) tooDeep += 1;
      continue;
    }
    const node: XmlNode = {
      name: localName(m[2]),
      attrs: localAttributes(
        source.slice(tagName.lastIndex, selfClosing ? end - 2 : end - 1)
      ),
      children: [],
      text: "",
    };
    stack[stack.length - 1].children.push(node);
    if (!selfClosing) stack.push(node);
  }
  return root;
}

/** First descendant along a path of local names (`child(n, "tx", "v")`). */
export function child(
  node: XmlNode | undefined,
  ...path: string[]
): XmlNode | undefined {
  let cur = node;
  for (let i = 0; i < path.length && cur; i += 1) {
    cur = cur.children.find((c) => c.name === path[i]);
  }
  return cur;
}

export function children(node: XmlNode | undefined, name: string): XmlNode[] {
  return node ? node.children.filter((c) => c.name === name) : [];
}

/** Depth-first search for the first node named `name`. */
export function find(
  node: XmlNode | undefined,
  name: string
): XmlNode | undefined {
  if (!node) return undefined;
  for (let i = 0; i < node.children.length; i += 1) {
    const c = node.children[i];
    if (c.name === name) return c;
    const hit = find(c, name);
    if (hit) return hit;
  }
  return undefined;
}

export function findAll(node: XmlNode | undefined, name: string): XmlNode[] {
  const out: XmlNode[] = [];
  const walk = (n: XmlNode) => {
    n.children.forEach((c) => {
      if (c.name === name) out.push(c);
      walk(c);
    });
  };
  if (node) walk(node);
  return out;
}

/** `val` attribute of a child element. */
export function val(node: XmlNode | undefined, ...path: string[]) {
  return child(node, ...path)?.attrs.val;
}

export function escapeXmlText(value: string) {
  return xmlText(value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}
