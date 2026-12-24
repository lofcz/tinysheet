import { act, fireEvent, render, waitFor } from "@testing-library/react";
import React from "react";
import { clipboardState, Context, getFlowdata } from "@lofcz/tinysheet-core";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";
import { stepFontSize } from "../src/components/Ribbon/commands/home/font";
import { showRibbonItem, showRibbonTab } from "./ribbonHelpers";

const num = (r: number, c: number, v: number, more: any = {}) => ({
  r,
  c,
  v: { v, m: String(v), ct: { fa: "General", t: "n" }, ...more },
});
const text = (r: number, c: number, v: string, more: any = {}) => ({
  r,
  c,
  v: { v, m: v, ct: { fa: "General", t: "g" }, ...more },
});

type Sel = { row: number[]; column: number[]; [k: string]: any };

function mount(sheet: any = {}, props: any = {}) {
  const ref = React.createRef<WorkbookInstance>();
  const { container } = render(
    <Workbook
      ref={ref}
      lang="en"
      data={[
        { name: "Sheet1", id: "s1", order: 0, row: 12, column: 8, ...sheet },
        { name: "Sheet2", id: "s2", order: 1, row: 12, column: 8 },
      ]}
      {...props}
    />
  );
  const api = () => ref.current!;
  const change = (recipe: (ctx: Context) => void) =>
    act(() => {
      (api() as any).setContext(recipe);
    });
  const read = <T,>(fn: (ctx: Context) => T): T => {
    let out: T;
    change((ctx) => {
      out = JSON.parse(JSON.stringify(fn(ctx) ?? null));
    });
    return out!;
  };
  const select = (...ranges: Sel[]) =>
    change((ctx) => {
      ctx.luckysheet_select_save = ranges.map((s) => ({
        row_focus: s.row[0],
        column_focus: s.column[0],
        ...s,
      })) as any;
    });
  select({ row: [0, 0], column: [0, 0] });
  const one = (s: string) => container.querySelector(s) as HTMLElement;
  const button = (item: string) =>
    showRibbonItem(container, item)!.querySelector("button")!;
  const click = (item: string) => {
    const b = button(item);
    b.focus();
    fireEvent.click(b);
  };
  const open = (item: string) => {
    const wrapper = showRibbonItem(container, item)!;
    const arrow = wrapper.querySelector<HTMLElement>("[aria-haspopup]")!;
    arrow.focus();
    fireEvent.click(arrow);
  };
  const entry = (id: string) =>
    document.querySelector<HTMLElement>(`[data-menu-id="${id}"]`)!;
  const pick = (item: string, ...ids: string[]) => {
    open(item);
    ids.forEach((id) => fireEvent.click(entry(id)));
  };
  const editor = () => one("#luckysheet-rich-text-editor");
  const edit = async (value: string) => {
    fireEvent.keyDown(one(".fortune-container"), { key: "F2", keyCode: 113 });
    await act(async () => {
      await new Promise((r) => setTimeout(r, 5));
    });
    editor().innerText = value;
    editor().textContent = value;
  };
  const value = (r: number, c: number) => api().getCellValue(r, c);
  return {
    container,
    api,
    change,
    read,
    select,
    one,
    button,
    click,
    open,
    entry,
    pick,
    editor,
    edit,
    value,
  };
}

const locked = (allow: Record<string, number> = {}) => ({
  authority: { sheet: 1, selectLockedCells: 1, ...allow },
});

class DOMRectStub {
  constructor(
    public left: number,
    public top: number
  ) {}

  width = 32;

  height = 32;

  get right() {
    return this.left + 32;
  }

  get bottom() {
    return this.top + 32;
  }
}

const alerted = () => !!document.querySelector(".fortune-modal-container");

function caret(el: HTMLElement, offset: number) {
  const node = el.firstChild ?? el;
  const range = document.createRange();
  range.setStart(node, offset);
  range.collapse(true);
  const sel = window.getSelection()!;
  sel.removeAllRanges();
  sel.addRange(range);
}

/** Opens a category of the Function Library and picks a function. */
function pickFunction(book: ReturnType<typeof mount>, name: string) {
  const b = book.button("functions-logical");
  fireEvent.pointerDown(b);
  fireEvent.click(b);
  fireEvent.click(book.entry(`fn:${name}`));
}

beforeAll(() => {
  Element.prototype.scrollIntoView = () => {};
});

describe("Function Library", () => {
  it("inserts after the = of a formula, text in it stays text", async () => {
    const book = mount();
    showRibbonTab(book.container, "formulas");
    await book.edit('="<img src=x>"');
    caret(book.editor(), 0);
    pickFunction(book, "IF");
    expect(book.editor().querySelector("img")).toBeNull();
    expect(book.editor().textContent).toBe('=IF("<img src=x>"');
  });

  it("inserts at the caret of the formula bar", async () => {
    const book = mount();
    showRibbonTab(book.container, "formulas");
    await book.edit("=A1+B1");
    const fx = book.one("#luckysheet-functionbox-cell");
    fx.textContent = "=A1+B1";
    fx.focus();
    await act(async () => {});
    fx.textContent = "=A1+B1";
    book.editor().textContent = "=A1+B1";
    caret(fx, 4);
    pickFunction(book, "IF");
    expect(book.editor().textContent).toBe("=A1+IF(B1");
  });

  it("does not edit a locked cell", () => {
    const book = mount({
      config: locked(),
      celldata: [text(0, 0, "keep")],
    });
    showRibbonTab(book.container, "formulas");
    pickFunction(book, "NOT");
    expect(book.read((ctx) => ctx.luckysheetCellUpdate)).toEqual([]);
    expect(book.editor().textContent).toBe("");
    expect(alerted()).toBe(true);
  });

  it("a composition's Enter does not insert a function", () => {
    const book = mount();
    book.click("insert-function");
    const search = document.querySelector<HTMLInputElement>(
      ".fortune-insert-function-search input"
    )!;
    fireEvent.keyDown(search, {
      key: "Enter",
      keyCode: 229,
      isComposing: true,
    });
    expect(
      document.querySelector(".fortune-insert-function-search input")
    ).not.toBeNull();
  });
});

describe("a cell being edited", () => {
  const rows = [1, 2, 3, 4].map((v, r) => num(r, 0, v));

  it("is entered before rows are deleted", async () => {
    const book = mount({ celldata: rows });
    book.select({ row: [1, 1], column: [0, 0] });
    await book.edit("99");
    book.pick("cells-delete", "delete-rows");
    expect(book.read((ctx) => ctx.luckysheetCellUpdate)).toEqual([]);
    expect([0, 1, 2].map((r) => book.value(r, 0))).toEqual([1, 3, 4]);
  });

  it("is entered before rows are inserted", async () => {
    const book = mount({ celldata: rows });
    book.select({ row: [1, 1], column: [0, 0] });
    await book.edit("99");
    book.pick("cells-insert", "insert-rows");
    expect(book.value(2, 0)).toBe(99);
    expect(book.value(1, 0) ?? null).toBeNull();
  });

  it("is entered before a sort", async () => {
    const book = mount({ celldata: rows });
    await book.edit("99");
    book.select({ row: [0, 3], column: [0, 0] });
    book.click("data-sort-desc");
    expect([0, 1, 2, 3].map((r) => book.value(r, 0))).toEqual([99, 4, 3, 2]);
  });

  it("keeps being edited while a function is inserted or a tab shown", async () => {
    const book = mount({ celldata: rows });
    await book.edit("=");
    showRibbonTab(book.container, "formulas");
    expect(book.read((ctx) => ctx.luckysheetCellUpdate)).toEqual([0, 0]);
    pickFunction(book, "NOT");
    expect(book.read((ctx) => ctx.luckysheetCellUpdate)).toEqual([0, 0]);
    expect(book.editor().textContent).toMatch(/^=NOT\(/);
  });
});

describe("the File menu", () => {
  it("saves what is being typed", async () => {
    const saved = jest.fn();
    const book: ReturnType<typeof mount> = mount(
      {},
      { onSaveAs: () => saved(book.value(0, 0)) }
    );
    await book.edit("typed");
    fireEvent.keyDown(book.editor(), { key: "f", altKey: true });
    fireEvent.click(book.entry("save-as"));
    fireEvent.click(book.entry("save-csv"));
    expect(saved).toHaveBeenCalledWith("typed");
  });
});

describe("protected sheets", () => {
  it("keep their notes when these cannot become comments", async () => {
    const note = { ps: { value: "a note", isShow: false } };
    const book = mount({
      config: locked({ editObjects: 0 }),
      celldata: [text(0, 0, "x", note)],
    });
    book.pick("review-notes", "convert-notes");
    const yes = Array.from(
      document.querySelectorAll<HTMLElement>(".fortune-modal-container button")
    ).find((b) => /^(ok|yes|convert)/i.test(b.textContent ?? ""));
    if (yes) fireEvent.click(yes);
    expect(book.read((ctx) => getFlowdata(ctx)![0][0]?.ps?.value)).toBe(
      "a note"
    );
  });

  it("do not take checkboxes", () => {
    const book = mount({ config: locked() });
    book.click("checkbox");
    expect(book.value(0, 0) ?? null).toBeNull();
  });

  it("do not take shapes without Edit Objects", () => {
    const book = mount({ config: locked({ editObjects: 0 }) });
    book.open("shapes");
    const tile = document.querySelector<HTMLElement>("[data-shape-key=rect]")!;
    fireEvent.click(tile);
    expect(book.read((ctx) => ctx.luckysheetfile[0].shapes ?? [])).toEqual([]);
    book.click("text-box");
    expect(book.read((ctx) => ctx.shapeDrawKind)).toBeNull();
  });

  it.each(["format-autofit-rows", "format-row-height"])(
    "keep their row heights: %s",
    (id) => {
      const book = mount({
        config: {
          ...locked({ formatRows: 0, formatColumns: 0 }),
          rowlen: { 0: 60 },
        },
      });
      book.pick("cells-format", id);
      expect(book.api().getRowHeight([0])[0]).toBe(60);
      expect(document.querySelector("#fortune-row-size-input")).toBeNull();
    }
  );

  it("report no deleted comments to the host", () => {
    const onCommentChange = jest.fn();
    const thread = {
      id: "t1",
      r: 0,
      c: 0,
      text: "hi",
      author: { id: "a", name: "A" },
      date: "2026-01-01T00:00:00Z",
      replies: [],
    };
    const sheet = { threadedComments: [thread], celldata: [text(0, 0, "x")] };
    const book = mount(
      { ...sheet, config: locked({ editObjects: 0 }) },
      { hooks: { onCommentChange } }
    );
    book.click("review-delete-comment");
    expect(onCommentChange).not.toHaveBeenCalled();
    const free = mount(sheet, { hooks: { onCommentChange } });
    free.pick("clear-format", "clear-comments");
    expect(onCommentChange).toHaveBeenCalledWith(
      expect.objectContaining({ type: "deleteThread", threadId: "t1" })
    );
  });
});

describe("Fill", () => {
  const series = (book: ReturnType<typeof mount>, opts: any) => {
    book.pick("fill", "fill-series");
    const dialog = document.querySelector<HTMLElement>(".ts-dialog")!;
    const radios = dialog.querySelectorAll<HTMLInputElement>("[type=radio]");
    if (opts.growth) fireEvent.click(radios[3]);
    const [step, stop] = Array.from(
      dialog.querySelectorAll<HTMLInputElement>(".ts-home-series-field input")
    );
    fireEvent.change(step, { target: { value: String(opts.step) } });
    fireEvent.blur(step);
    if (opts.stop != null)
      fireEvent.change(stop, { target: { value: String(opts.stop) } });
    fireEvent.click(dialog.querySelector(".ts-btn--primary")!);
  };

  it("Growth falls towards its stop value", () => {
    const book = mount({ celldata: [num(0, 0, 100)] });
    book.select({ row: [0, 5], column: [0, 0] });
    series(book, { growth: true, step: "0.5", stop: 10 });
    expect([0, 1, 2, 3, 4].map((r) => book.value(r, 0) ?? null)).toEqual([
      100,
      50,
      25,
      12.5,
      null,
    ]);
  });

  it("a series of dates stays dates", () => {
    const book = mount({
      celldata: [
        num(0, 0, 46023, { m: "1/1/2026", ct: { fa: "m/d/yyyy", t: "d" } }),
      ],
    });
    book.select({ row: [0, 2], column: [0, 0] });
    series(book, { step: 1 });
    expect(book.api().getCellValue(1, 0, { type: "m" })).toBe("1/2/2026");
    expect(book.value(2, 0)).toBe(46025);
  });

  it("Up leaves merged cells alone", () => {
    const book = mount({
      celldata: [
        num(0, 0, 1, { mc: { r: 0, c: 0, rs: 2, cs: 1 } }),
        { r: 1, c: 0, v: { mc: { r: 0, c: 0 } } },
        num(2, 0, 5),
      ],
      config: { merge: { "0_0": { r: 0, c: 0, rs: 2, cs: 1 } } },
    });
    book.select({ row: [0, 2], column: [0, 0] });
    book.pick("fill", "fill-up");
    expect(
      book.read((ctx) =>
        getFlowdata(ctx)!
          .slice(0, 2)
          .map((r) => r[0]?.mc)
      )
    ).toEqual([
      { r: 0, c: 0, rs: 2, cs: 1 },
      { r: 0, c: 0 },
    ]);
  });
});

describe("Merge", () => {
  const merged = {
    celldata: [
      text(0, 0, "a"),
      num(1, 1, 1, { mc: { r: 1, c: 1, rs: 2, cs: 2 } }),
      { r: 1, c: 2, v: { mc: { r: 1, c: 1 } } },
      { r: 2, c: 1, v: { mc: { r: 1, c: 1 } } },
      { r: 2, c: 2, v: { mc: { r: 1, c: 1 } } },
    ],
    config: { merge: { "1_1": { r: 1, c: 1, rs: 2, cs: 2 } } },
  };
  const merges = (book: ReturnType<typeof mount>) =>
    book.read((ctx) => ctx.luckysheetfile[0].config?.merge ?? {});

  it("Unmerge splits every merge of the selection", () => {
    const book = mount(merged);
    book.select({ row: [0, 3], column: [0, 3] });
    book.pick("merge-cell", "merge-cancel");
    expect(merges(book)).toEqual({});
  });

  it("Merge Cells and Merge & Center take in the merges of the selection", () => {
    ["merge-cells", "merge-center"].forEach((id) => {
      const book = mount(merged);
      book.select({ row: [0, 3], column: [0, 3] });
      book.pick("merge-cell", id);
      expect(merges(book)).toEqual({ "0_0": { r: 0, c: 0, rs: 4, cs: 4 } });
    });
  });

  it("a refused merge does not centre", () => {
    const book = mount({ ...merged });
    book.select({ row: [0, 1], column: [0, 1] });
    book.click("merge-cell");
    expect(book.api().getCellValue(0, 0, { type: "ht" }) ?? null).toBeNull();
  });
});

describe("several selected ranges", () => {
  const celldata = [0, 1, 2, 3, 4, 5].map((r) => num(r, 0, r + 1));
  const row = (r: number) => ({
    row: [r, r],
    column: [0, 7],
    row_select: true,
  });
  const column = (book: ReturnType<typeof mount>, n: number) =>
    Array.from({ length: n }, (_x, r) => book.value(r, 0) ?? null);

  it("Delete removes every selected row, one undo brings them back", () => {
    const book = mount({ celldata });
    book.select(row(1), row(4));
    book.click("cells-delete");
    expect(column(book, 5)).toEqual([1, 3, 4, 6, null]);
    book.click("undo");
    expect(column(book, 6)).toEqual([1, 2, 3, 4, 5, 6]);
  });

  it("Insert adds a row above each", () => {
    const book = mount({ celldata });
    book.select(row(1), row(4));
    book.pick("cells-insert", "insert-rows");
    expect(column(book, 8)).toEqual([1, null, 2, 3, 4, null, 5, 6]);
  });

  it("Row Height and Hide apply to all of them", () => {
    const book = mount({ celldata });
    book.select(row(1), row(4));
    book.pick("cells-format", "format-row-height");
    const input = document.querySelector<HTMLInputElement>(
      "#fortune-row-size-input"
    )!;
    fireEvent.change(input, { target: { value: "50" } });
    fireEvent.keyDown(input, { key: "Enter" });
    expect(book.api().getRowHeight([1, 4])).toEqual({ 1: 50, 4: 50 });
    book.select(row(1), row(4));
    book.pick("cells-format", "format-hide-unhide", "hide-rows");
    expect(Object.keys(book.read((ctx) => ctx.config.rowhidden ?? {}))).toEqual(
      ["1", "4"]
    );
    expect(
      book
        .api()
        .getSelection()!
        .map((s) => s.row)
    ).toEqual([
      [1, 1],
      [4, 4],
    ]);
    book.select(row(1), row(4));
    book.pick("cells-format", "format-hide-unhide", "unhide-rows");
    expect(book.read((ctx) => ctx.config.rowhidden ?? {})).toEqual({});
  });
});

describe("Sort & Filter", () => {
  it("Home's Clear and Reapply work on a table's filter", () => {
    const book = mount({
      celldata: [text(0, 0, "h"), num(1, 0, 1), num(2, 0, 2)],
      tables: [
        {
          name: "Table1",
          range: { row: [0, 2], column: [0, 0] },
          headerRow: true,
          filterButton: true,
          columns: [{ name: "h" }],
        },
      ],
    });
    book.open("sort-filter");
    expect(book.entry("filter-toggle").getAttribute("aria-checked")).toBe(
      "true"
    );
    expect(book.entry("filter-clear").getAttribute("aria-disabled")).toBeNull();
    expect(
      book.entry("filter-reapply").getAttribute("aria-disabled")
    ).toBeNull();
  });

  it("the Data tab says why it cannot sort", () => {
    const book = mount({ celldata: [num(0, 0, 2), num(1, 0, 1)] });
    book.select(
      { row: [0, 1], column: [0, 0] },
      { row: [3, 4], column: [0, 0] }
    );
    book.click("data-sort-asc");
    expect(alerted()).toBe(true);
  });

  it("the filter shortcut leaves a read-only workbook alone", () => {
    const book = mount({ celldata: [text(0, 0, "h")] }, { allowEdit: false });
    fireEvent.keyDown(book.one(".fortune-container"), {
      key: "L",
      code: "KeyL",
      ctrlKey: true,
      shiftKey: true,
    });
    expect(book.read((ctx) => ctx.luckysheet_filter_save)).toBeNull();
  });
});

describe("sheets", () => {
  it("Insert Sheet keeps the selection of the sheet it leaves", async () => {
    const book = mount();
    book.select({ row: [2, 2], column: [1, 1] });
    book.pick("cells-insert", "insert-sheet");
    expect(book.read((ctx) => ctx.luckysheetfile.length)).toBe(3);
    fireEvent.click(book.one('[data-sheet-id="s1"]'));
    await waitFor(() =>
      expect(book.api().getSelection()).toEqual([
        { row: [2, 2], column: [1, 1] },
      ])
    );
  });

  it("Rename finds the tab of any sheet id", () => {
    const book = mount({ id: 'a"]b' });
    book.pick("cells-format", "format-rename-sheet");
    expect(book.one(".luckysheet-sheets-item-editing")).not.toBeNull();
  });
});

describe("Clipboard", () => {
  const clipboard = (readText: () => Promise<string>) =>
    Object.defineProperty(navigator, "clipboard", {
      value: { readText },
      configurable: true,
    });
  afterEach(() => {
    delete (navigator as any).clipboard;
    sessionStorage.clear();
  });

  it("Paste does not repeat an old copy once the clipboard holds a picture", async () => {
    document.execCommand = jest.fn(() => true) as any;
    const book = mount({ celldata: [text(0, 0, "old")] });
    book.click("copy");
    expect(clipboardState.text).toBe("old");
    clipboard(async () => "");
    book.select({ row: [3, 3], column: [0, 0] });
    await act(async () => {
      book.click("paste");
    });
    expect(book.value(3, 0) ?? null).toBeNull();
    // no access to the clipboard: this page's copy
    clipboard(() => Promise.reject(new Error("denied")));
    await act(async () => {
      book.click("paste");
    });
    await waitFor(() => expect(book.value(3, 0)).toBe("old"));
  });

  it("a refused Cut does not turn the last copy into a cut", () => {
    document.execCommand = jest.fn(() => true) as any;
    const book = mount({ celldata: [text(0, 0, "old")] });
    book.click("copy");
    book.select(
      { row: [0, 0], column: [0, 0] },
      { row: [2, 3], column: [2, 3] }
    );
    book.click("cut");
    expect(book.read((ctx) => ctx.luckysheet_paste_iscut)).toBe(false);
  });
});

describe("keyboard", () => {
  it.each([
    ["calculate-now"],
    ["outline"],
    ["freeze"],
    ["checkbox"],
    ["zoom-100"],
    ["undo"],
  ])("goes back to the sheet after %s", (item) => {
    const book = mount();
    book.change(() => {});
    const b = book.button(item);
    if (b.hasAttribute("disabled")) {
      act(() => {
        book.api().setCellValue(0, 0, 5);
      });
    }
    book.click(item);
    if (alerted() || document.querySelector(".ts-dialog")) return;
    expect(document.activeElement).toBe(book.editor());
  });

  it("goes back to the sheet after a check box", () => {
    const book = mount();
    const box = showRibbonItem(book.container, "show-gridlines")!.querySelector(
      "input"
    )!;
    box.focus();
    fireEvent.click(box);
    expect(document.activeElement).toBe(book.editor());
  });

  it("only Ctrl+F1 collapses the ribbon", () => {
    const book = mount();
    const collapsed = () => !!book.one(".fortune-ribbon--collapsed");
    const press = (more: any) =>
      fireEvent.keyDown(book.one(".fortune-container"), {
        key: "F1",
        ctrlKey: true,
        ...more,
      });
    press({ shiftKey: true });
    expect(collapsed()).toBe(false);
    press({ altKey: true });
    expect(collapsed()).toBe(false);
    press({});
    expect(collapsed()).toBe(true);
  });
});

describe("Font size", () => {
  it("takes a decimal comma", () => {
    const book = mount();
    const box = book.one('.fortune-ribbon input[aria-label="Font Size"]');
    fireEvent.change(box, { target: { value: "10,5" } });
    fireEvent.keyDown(box, { key: "Enter" });
    expect(book.api().getCellValue(0, 0, { type: "fs" })).toBe(10.5);
  });

  it("steps by ten above 72 both ways", () => {
    expect([80, 90, 95, 409].map((s) => stepFontSize(s, -1))).toEqual([
      72, 80, 90, 400,
    ]);
  });
});

describe("Notes", () => {
  it("become comments the host hears of", () => {
    const onCommentChange = jest.fn();
    const book = mount(
      {
        celldata: [text(0, 0, "x", { ps: { value: "a note", isShow: false } })],
      },
      { hooks: { onCommentChange } }
    );
    book.pick("review-notes", "convert-notes");
    fireEvent.click(
      document.querySelector(".fortune-modal-container .ts-btn--primary")!
    );
    expect(book.read((ctx) => getFlowdata(ctx)![0][0]?.ps)).toBeNull();
    expect(onCommentChange).toHaveBeenCalledTimes(1);
    expect(onCommentChange.mock.calls[0][0]).toMatchObject({
      type: "add",
      sheetId: "s1",
      post: { text: "a note" },
    });
  });
});

describe("pictures", () => {
  it("do not land on a sheet shown while they were read", async () => {
    const book = mount();
    const input = showRibbonItem(
      book.container,
      "pictures"
    )!.querySelector<HTMLInputElement>("[data-picture-input=in-cell]")!;
    const picture = new File(["<svg/>"], "a.svg", { type: "image/svg+xml" });
    fireEvent.change(input, { target: { files: [picture] } });
    act(() => book.api().activateSheet({ id: "s2" }));
    await act(async () => {
      await new Promise((r) => setTimeout(r, 50));
    });
    expect(
      book.read((ctx) => ctx.luckysheetfile.map((s) => !!s.data?.[0]?.[0]?.img))
    ).toEqual([false, false]);
  });
});

describe("scaling", () => {
  it("watches the command row that is there after collapsing", () => {
    const watched = new Set<Element>();
    const original = (window as any).ResizeObserver;
    (window as any).ResizeObserver = class {
      own: Element[] = [];

      observe(el: Element) {
        this.own.push(el);
        watched.add(el);
      }

      disconnect() {
        this.own.forEach((el) => watched.delete(el));
      }

      unobserve() {}
    };
    try {
      const book = mount();
      const row = () => book.one(".fortune-ribbon-commands");
      expect(watched.has(row())).toBe(true);
      const toggle = book.one(".fortune-ribbon-toggle");
      fireEvent.click(toggle);
      expect(row()).toBeNull();
      fireEvent.click(toggle);
      expect(watched.has(row())).toBe(true);
    } finally {
      (window as any).ResizeObserver = original;
    }
  });
});

describe("a locked cell", () => {
  it.each(["calculate-now", "calculate-sheet"])(
    "leaves %s available",
    (item) => {
      const book = mount({ config: locked() });
      expect((book.button(item) as HTMLButtonElement).disabled).toBe(false);
    }
  );
});

describe("the shape gallery", () => {
  it("moves by rows with Up and Down", () => {
    const book = mount();
    book.open("shapes");
    const tiles = Array.from(
      document.querySelectorAll<HTMLElement>(".ts-shape-gallery-tile")
    );
    // four tiles to a row
    tiles.forEach((tile, i) => {
      const x = (i % 4) * 32;
      const y = Math.floor(i / 4) * 32;
      tile.getBoundingClientRect = () => new DOMRectStub(x, y) as DOMRect;
    });
    tiles[1].focus();
    fireEvent.keyDown(tiles[1], { key: "ArrowDown" });
    expect(document.activeElement).toBe(tiles[5]);
    fireEvent.keyDown(tiles[5], { key: "ArrowUp" });
    expect(document.activeElement).toBe(tiles[1]);
    fireEvent.keyDown(tiles[1], { key: "End" });
    expect(document.activeElement).toBe(tiles[tiles.length - 1]);
    fireEvent.keyDown(tiles[tiles.length - 1], { key: "Home" });
    expect(document.activeElement).toBe(tiles[0]);
  });
});
