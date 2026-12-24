import { escapeHtml } from "@lofcz/tinysheet-core";

/** The text of an editor, without the line a last <br> only reserves. */
function editorText(el: HTMLElement) {
  const text = el.innerText;
  return text.endsWith("\n") && !el.textContent?.endsWith("\n")
    ? text.slice(0, -1)
    : text;
}

/** Replaces characters `from`..`to` of the text in `el`, runs keep formats. */
function replaceText(
  el: HTMLElement,
  from: number,
  to: number,
  inserted: string
) {
  const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
  const nodes: Text[] = [];
  while (walker.nextNode()) nodes.push(walker.currentNode as Text);
  let at = 0;
  let rest = inserted;
  nodes.forEach((node, i) => {
    const start = at;
    const end = start + node.data.length;
    at = end;
    // typed text has the format of the character before it
    const takes = rest !== "" && (from <= end || i === nodes.length - 1);
    if (!takes && (to <= start || from >= end)) return;
    const a = Math.min(Math.max(from - start, 0), node.data.length);
    const b = Math.min(Math.max(to - start, a), node.data.length);
    node.data =
      node.data.slice(0, a) + (takes ? rest : "") + node.data.slice(b);
    if (takes) rest = "";
  });
}

/**
 * Brings the text of the formula bar into the cell editor, which is what a
 * commit enters. Rich text keeps the formats of its characters.
 */
export function mirrorText(bar: HTMLElement, cell: HTMLElement) {
  const text = editorText(bar);
  const old = editorText(cell);
  if (text === old) return;
  const rich =
    cell.innerHTML.startsWith("<span") &&
    old === cell.textContent &&
    !old.startsWith("=") &&
    !text.startsWith("=") &&
    text !== "";
  if (!rich) {
    cell.innerHTML = escapeHtml(text);
    return;
  }
  let start = 0;
  while (start < old.length && old[start] === text[start]) start += 1;
  let same = 0;
  while (
    same < Math.min(old.length, text.length) - start &&
    old[old.length - 1 - same] === text[text.length - 1 - same]
  ) {
    same += 1;
  }
  replaceText(
    cell,
    start,
    old.length - same,
    text.slice(start, text.length - same)
  );
}
