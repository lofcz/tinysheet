import { makeContext } from "../formula/helpers";
import clipboardModule, {
  cssUnescape,
  elementText,
  normalizeColor,
  parseClipboardHtml,
  parseCssDeclarations,
  parseStyleSheet,
  rangeToClipboard,
} from "../../src/modules/clipboard";

const LIMIT = 5000;

function fast(run) {
  const start = Date.now();
  const result = run();
  expect(Date.now() - start).toBeLessThan(LIMIT);
  return result;
}

const el = (html) => {
  const div = document.createElement("div");
  div.innerHTML = html;
  return div;
};

describe("table spans", () => {
  test("a rowspan ends with its row group", () => {
    const parsed = parseClipboardHtml(
      "<table><tbody><tr><td rowspan=5>a</td><td>b</td></tr>" +
        "<tr><td>c</td></tr></tbody>" +
        "<tbody><tr><td>d</td><td>e</td></tr></tbody></table>"
    );
    expect(parsed.cells.map((row) => row.map((c) => c?.v))).toEqual([
      ["a", "b"],
      [undefined, "c"],
      ["d", "e"],
    ]);
    expect(parsed.cells[0][0].mc).toEqual({ r: 0, c: 0, rs: 2, cs: 1 });
  });

  test("rowspan=0 reaches the end of the row group", () => {
    const parsed = parseClipboardHtml(
      "<table><tr><td rowspan=0>a</td><td>b</td></tr><tr><td>c</td></tr>" +
        "<tr><td>d</td></tr></table>"
    );
    expect(parsed.cells[0][0].mc).toEqual({ r: 0, c: 0, rs: 3, cs: 1 });
    expect(parsed.cells[2][1].v).toBe("d");
  });

  test("spans are limited like in HTML", () => {
    const parsed = parseClipboardHtml(
      "<table><colgroup><col span=100000 width=9></colgroup>" +
        "<tr><td colspan=100000 rowspan=100000>a</td></tr></table>"
    );
    expect(parsed.cells).toHaveLength(1);
    expect(parsed.cells[0]).toHaveLength(1000);
    expect(parsed.colWidths).toHaveLength(1000);
  });
});

describe("cell text", () => {
  test("the end of a block is a line break", () => {
    expect(elementText(el("a<div>b</div>c"))).toBe("a\nb\nc");
    expect(elementText(el("<p>a</p>b"))).toBe("a\nb");
    expect(elementText(el("<div>a</div><div>b</div>"))).toBe("a\nb");
    expect(elementText(el("<ul><li>a</li><li>b</li></ul>"))).toBe("a\nb");
    expect(elementText(el("<div>a</div>\n  <div>b</div>"))).toBe("a\nb");
    expect(elementText(el("a<br><div>b</div>"))).toBe("a\nb");
    expect(elementText(el("a<br><br>b"))).toBe("a\n\nb");
  });

  test("many line breaks and spaces inside a cell", () => {
    const breaks = el("");
    for (let i = 0; i < 150000; i += 1)
      breaks.append(document.createElement("br"));
    breaks.append("x");
    breaks.prepend("x");
    expect(fast(() => elementText(breaks))).toHaveLength(150002);
    const spaces = el("x");
    for (let i = 0; i < 150000; i += 1) spaces.append(" ");
    spaces.append("x");
    fast(() => elementText(spaces));
  });
});

describe("CSS of pasted cells", () => {
  test("character escapes outside Unicode are replacement characters", () => {
    expect(cssUnescape("\\ffffff x")).toBe("\ufffdx");
    expect(cssUnescape("\\0022")).toBe('"');
    expect(cssUnescape("\\00d800")).not.toMatch(/\ud800/);
  });

  test("names of Object.prototype are not colours, formats or fonts", () => {
    expect(typeof (normalizeColor("constructor") ?? "")).toBe("string");
    const { cells } = parseClipboardHtml(
      '<table><tr><td style="color:constructor;font-family:constructor;' +
        'mso-number-format:constructor">12</td></tr></table>',
      { fontjson: { arial: 1 } }
    );
    expect(JSON.parse(JSON.stringify(cells))).toEqual(cells);
    expect(cells[0][0].ff).toBe("constructor");
  });

  test("only the colour of a background is a fill", () => {
    const bg = (css) =>
      parseClipboardHtml(
        `<table><tr><td style="background:${css}">1</td></tr></table>`
      ).cells[0][0].bg;
    expect(bg("url(http://example.com/a.png)")).toBeUndefined();
    expect(bg("url(a.png) no-repeat #FFCC00")).toBe("#ffcc00");
    expect(bg("rgb(255, 0, 0) none repeat scroll")).toBe("#ff0000");
    expect(bg("yellow none")).toBe("#ffff00");
    expect(bg("var(--x)")).toBeUndefined();
    expect(bg("bisque")).toBe("bisque");
    expect(bg("#fc0f")).toBe("#ffcc00");
  });

  test("a value with a long run of spaces", () => {
    const value = `a${" ".repeat(150000)}b`;
    expect(fast(() => parseCssDeclarations(`x:${value}`)).x).toBe(value);
    expect(parseCssDeclarations("color: red  !IMPORTANT ; b:c")).toEqual({
      color: "red",
      b: "c",
    });
  });

  test("style sheets without rules, with open comments", () => {
    expect(fast(() => parseStyleSheet("a".repeat(200000)))).toEqual({});
    expect(fast(() => parseStyleSheet("/*".repeat(150000)))).toEqual({});
    expect(
      parseStyleSheet(
        "<!-- td {a:1} /* x{} */ @media all { .b, .C {b:2} } td{c:3} -->"
      )
    ).toEqual({ td: { a: "1", c: "3" }, ".b": { b: "2" }, ".c": { b: "2" } });
  });

  test("an infinite number is not a number", () => {
    const { cells } = parseClipboardHtml(
      '<table><tr><td x:num="1e999">big</td></tr></table>'
    );
    expect(cells[0][0].v).toBe("big");
  });
});

describe("writing", () => {
  const { writeHtml } = clipboardModule;
  let container;
  beforeEach(() => {
    jest.useFakeTimers();
    document.execCommand = jest.fn();
    container = document.createElement("div");
    container.className = "fortune-container";
    container.innerHTML = "<input>";
    document.body.append(container);
  });
  afterEach(() => {
    jest.useRealTimers();
    container.remove();
  });

  test("the copied style sheet does not stay in the page", () => {
    writeHtml("<style>td{vertical-align:bottom}</style><p>x</p>", "x");
    expect(container.querySelector("style")).toBeNull();
  });

  test("a copy larger than the session storage gives the focus back", () => {
    const input = container.querySelector("input");
    input.focus();
    const setItem = jest
      .spyOn(Storage.prototype, "setItem")
      .mockImplementation(() => {
        throw new Error("QuotaExceededError");
      });
    sessionStorage.removeItem("localClipboard");
    writeHtml("<p>x</p>", "x");
    setItem.mockRestore();
    jest.runAllTimers();
    expect(document.activeElement).toBe(input);
  });

  test("copying a long selection", () => {
    const ctx = makeContext({ rows: 2, cols: 1 });
    const rows = 300000;
    ctx.luckysheetfile[0].data = Array.from({ length: rows }, () => [null]);
    const { text } = fast(() =>
      rangeToClipboard(ctx, "id_1", [{ row: [0, rows - 1], column: [0, 0] }])
    );
    expect(text).toHaveLength((rows - 1) * 2);
  });
});
