import { makeContext } from "../formula/helpers";
import { handleFormulaInput, rangeSetValue } from "../../src/modules/formula";
import { updateInlineStringFormat } from "../../src/modules/inline-string";

const IMG = '<img src="x" onerror="window.ran=1">';

function editors(text, mirrorId = "luckysheet-functionbox-cell") {
  document.body.innerHTML = "";
  const [editor, mirror] = ["editor", mirrorId].map((id) => {
    const el = document.createElement("div");
    el.id = id;
    document.body.appendChild(el);
    return el;
  });
  editor.textContent = text;
  editor.innerText = text; // not in jsdom
  return { editor, mirror };
}

describe("typed text in the other editor", () => {
  const ids = ["luckysheet-functionbox-cell", "luckysheet-rich-text-editor"];
  const cases = ids.flatMap((id) =>
    [IMG, "a&lt;b", "<script>1</script>", "a & b"].map((text) => [id, text])
  );

  test.each(cases)("%s mirrors %s as typed", (id, text) => {
    const { editor, mirror } = editors(text, id);
    handleFormulaInput(makeContext(), mirror, editor, 65, "x");
    expect(mirror.textContent).toBe(text);
    expect(document.querySelector("img, script")).toBeNull();
  });

  test.each(cases)("%s shows %s after its = is deleted", (id, text) => {
    const { editor, mirror } = editors(text, id);
    handleFormulaInput(makeContext(), mirror, editor, 8, `=${text}`);
    expect(mirror.textContent).toBe(text);
    expect(editor.textContent).toBe(text);
    expect(document.querySelector("img, script")).toBeNull();
  });
});

describe("a reference picked on a sheet with markup in its name", () => {
  const SHEET = '<img src="x" onerror="window.ran=1">';

  test.each([
    ["added to the formula", {}],
    ["replacing the picked one", { rangestart: true, rangechangeindex: 0 }],
  ])("%s stays text", (_label, cache) => {
    const { editor, mirror } = editors("");
    editor.innerHTML =
      '<span dir="auto">=</span><span class="fortune-formula-functionrange-cell" rangeindex="0">A1</span>';
    const ctx = makeContext();
    const sheet = ctx.luckysheetfile.find((s) => s.id === ctx.currentSheetId);
    sheet.name = SHEET;
    Object.assign(ctx.formulaCache, { rangetosheet: "other" }, cache);
    window.getSelection().collapse(editor.firstChild.firstChild, 1);
    rangeSetValue(ctx, editor, { row: [1, 1], column: [1, 1] }, mirror);
    expect(editor.textContent).toContain(`'${SHEET}'!B2`);
    expect(mirror.textContent).toBe(editor.textContent);
    expect(document.querySelector("img")).toBeNull();
  });
});

describe("formatting a part of the edited text", () => {
  const select = (from, start, to, end) => {
    const range = document.createRange();
    range.setStart(from, start);
    range.setEnd(to, end);
    const selection = window.getSelection();
    selection.removeAllRanges();
    selection.addRange(range);
  };
  const bold = (editor) => updateInlineStringFormat({}, {}, "bl", 1, editor);
  const runs = (editor) =>
    [...editor.querySelectorAll("span")].map((s) => [
      s.textContent,
      s.style.fontWeight === "bold",
    ]);

  test.each([
    ["a&b", 1, 2, ["a", "&", "b"]],
    ["1 < 2 > 0", 4, 5, ["1 < ", "2", " > 0"]],
    [`x ${IMG} y`, 2, 2 + IMG.length, ["x ", IMG, " y"]],
    ["a&lt;b", 0, 5, ["a&lt;", "b"]],
  ])("in %s", (text, start, end, parts) => {
    const { editor } = editors(text);
    select(editor.firstChild, start, editor.firstChild, end);
    bold(editor);
    const middle = text.slice(start, end);
    expect(runs(editor)).toEqual(parts.map((p) => [p, p === middle]));
    expect(window.getSelection().toString()).toBe(middle);
    expect(document.querySelector("img")).toBeNull();
  });

  test("inside a run that typing split into two text nodes", () => {
    const { editor } = editors("");
    editor.innerHTML = "<span style='color:red'></span>";
    const span = editor.firstChild;
    span.append("one ", "two");
    select(span.lastChild, 0, span.lastChild, 3);
    bold(editor);
    expect(runs(editor)).toEqual([
      ["one ", false],
      ["two", true],
    ]);
  });

  test("across runs", () => {
    const { editor } = editors("");
    ["p&q", "<i>", "r&s", "t<u"].forEach((text) => {
      const span = document.createElement("span");
      span.textContent = text;
      span.style.color = "red";
      editor.appendChild(span);
    });
    const spans = editor.querySelectorAll("span");
    select(spans[0].firstChild, 2, spans[2].firstChild, 1);
    bold(editor);
    expect(editor.textContent).toBe("p&q<i>r&st<u");
    expect(runs(editor)).toEqual([
      ["p&", false],
      ["q", true],
      ["<i>", true],
      ["r", true],
      ["&s", false],
      ["t<u", false],
    ]);
    expect(window.getSelection().toString()).toBe("q<i>r");
  });

  test("keeps a font name with an apostrophe", () => {
    const { editor } = editors("");
    const span = document.createElement("span");
    span.textContent = "ab";
    span.style.fontFamily = '"O\'Neil"';
    editor.appendChild(span);
    select(span.firstChild, 0, span.firstChild, 1);
    bold(editor);
    expect(runs(editor)).toEqual([
      ["a", true],
      ["b", false],
    ]);
    expect(editor.lastChild.style.fontFamily).toContain("O'Neil");
  });
});
