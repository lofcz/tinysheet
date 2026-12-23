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

const ENTITIES: Record<string, string> = {
  amp: "&",
  lt: "<",
  gt: ">",
  quot: '"',
  apos: "'",
};

export function decodeXmlEntities(value: string) {
  return value.replace(/&(#x[0-9a-f]+|#\d+|\w+);/gi, (whole, code: string) => {
    if (code[0] === "#") {
      const n =
        code[1] === "x" || code[1] === "X"
          ? parseInt(code.slice(2), 16)
          : parseInt(code.slice(1), 10);
      return Number.isFinite(n) ? String.fromCodePoint(n) : whole;
    }
    return ENTITIES[code] ?? whole;
  });
}

function localName(name: string) {
  const i = name.indexOf(":");
  return i >= 0 ? name.slice(i + 1) : name;
}

/**
 * Replaces every `open … close` section. An opening without a closing ends
 * the scan: nothing after it can be closed either, so the time stays linear.
 */
function replaceSections(
  xml: string,
  open: string,
  close: string,
  replace: (inner: string) => string
) {
  let out = "";
  let at = 0;
  for (;;) {
    const start = xml.indexOf(open, at);
    if (start < 0) break;
    const end = xml.indexOf(close, start + open.length);
    if (end < 0) break;
    out += xml.slice(at, start) + replace(xml.slice(start + open.length, end));
    at = end + close.length;
  }
  return at === 0 ? xml : out + xml.slice(at);
}

function parseAttributes(source: string) {
  const attrs: Record<string, string> = {};
  // The value is optional so that a name without one is consumed whole
  // instead of being tried again from each of its characters.
  const re = /([^\s=]+)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'))?/g;
  let m = re.exec(source);
  while (m) {
    const value = m[2] ?? m[3];
    if (value != null) attrs[localName(m[1])] = decodeXmlEntities(value);
    m = re.exec(source);
  }
  return attrs;
}

/**
 * Reads untrusted workbook parts, so every step moves forward only: the time
 * is linear in the length of the part, well-formed or not.
 */
export function parseXml(xml: string): XmlNode {
  const root: XmlNode = { name: "#root", attrs: {}, children: [], text: "" };
  const stack: XmlNode[] = [root];
  let source = replaceSections(xml, "<?", "?>", () => "");
  source = replaceSections(source, "<!--", "-->", () => "");
  source = replaceSections(source, "<![CDATA[", "]]>", (text) =>
    text.replace(/&/g, "&amp;").replace(/</g, "&lt;")
  );
  const tagName = /(\/?)([^\s/>]+)/y;
  let at = 0;
  let tagEnd = -1;
  while (at < source.length) {
    const parent = stack[stack.length - 1];
    if (source[at] !== "<") {
      const next = source.indexOf("<", at);
      const end = next < 0 ? source.length : next;
      parent.text += decodeXmlEntities(source.slice(at, end));
      at = end;
      continue;
    }
    // One search per ">": it is only looked up again once it is behind.
    if (tagEnd < at) {
      tagEnd = source.indexOf(">", at);
      if (tagEnd < 0) tagEnd = source.length;
    }
    tagName.lastIndex = at + 1;
    const m = tagEnd < source.length ? tagName.exec(source) : null;
    if (!m) {
      at += 1; // a stray "<"
      continue;
    }
    if (m[1]) {
      if (stack.length > 1) stack.pop();
    } else {
      const selfClosing =
        source[tagEnd - 1] === "/" && tagName.lastIndex < tagEnd;
      const node: XmlNode = {
        name: localName(m[2]),
        attrs: parseAttributes(
          source.slice(tagName.lastIndex, selfClosing ? tagEnd - 1 : tagEnd)
        ),
        children: [],
        text: "",
      };
      parent.children.push(node);
      if (!selfClosing) stack.push(node);
    }
    at = tagEnd + 1;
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
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}
