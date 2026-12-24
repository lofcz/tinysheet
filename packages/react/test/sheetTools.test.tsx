import { act, fireEvent, render, waitFor } from "@testing-library/react";
import React from "react";
import { Context, protectSheet, saveDefinedName } from "@lofcz/tinysheet-core";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";
import { showRibbonItem } from "./ribbonHelpers";

const text = (r: number, c: number, v: string, more: any = {}) => ({
  r,
  c,
  v: { v, m: v, ct: { fa: "General", t: "g" }, ...more },
});

function mount(sheet: any = {}, props: any = {}) {
  const ref = React.createRef<WorkbookInstance>();
  const { container } = render(
    <Workbook
      ref={ref}
      lang="en"
      data={[
        { name: "Sheet1", id: "s1", order: 0, row: 12, column: 8, ...sheet },
        { name: "Sheet2", id: "s2", order: 1, row: 12, column: 8 },
        { name: "Sheet3", id: "s3", order: 2, row: 12, column: 8 },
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
  const select = (...ranges: any[]) =>
    change((ctx) => {
      ctx.luckysheet_select_save = ranges.map((s) => ({
        row_focus: s.row[0],
        column_focus: s.column[0],
        ...s,
      }));
    });
  select({ row: [0, 0], column: [0, 0] });
  const one = (s: string) => document.querySelector<HTMLElement>(s)!;
  const editor = () => one("#luckysheet-rich-text-editor");
  const key = (init: any, target: Element = editor()) => {
    (target as HTMLElement).focus();
    return fireEvent.keyDown(target, init);
  };
  const altDown = (target?: Element) =>
    key({ key: "ArrowDown", altKey: true }, target);
  const cellMenu = () => {
    key({ key: "F10", shiftKey: true });
    return one(".fortune-cell-menu");
  };
  const entry = (id: string) => one(`[data-key="${id}"]`);
  const tab = (id: string) => one(`[data-sheet-id="${id}"]`);
  const cell = (r: number, c: number) => api().getCellValue(r, c);
  const pick = (id: string) => {
    cellMenu();
    fireEvent.click(entry(id));
  };
  return {
    container,
    api,
    change,
    read,
    select,
    one,
    editor,
    key,
    altDown,
    cellMenu,
    entry,
    tab,
    cell,
    pick,
  };
}

const row = (r: number) => ({
  row: [r, r],
  column: [0, 7],
  row_select: true,
});

describe("Alt+Down", () => {
  const list = [text(0, 0, "pear"), text(1, 0, "apple")];

  it("offers the entries of the column, not in a locked cell", () => {
    const book = mount({ celldata: list });
    book.select({ row: [2, 2], column: [0, 0] });
    book.change((ctx) => {
      protectSheet(ctx, "s1", {});
    });
    book.altDown();
    expect(book.one(".fortune-pick-list")).toBeNull();
    expect(book.cell(2, 0)).toBeNull();
  });

  it("enters a picked text as it is", () => {
    const book = mount({ celldata: [text(0, 0, "0012", { qp: 1 })] });
    book.select({ row: [1, 1], column: [0, 0] });
    book.altDown();
    fireEvent.keyDown(book.one(".fortune-pick-list"), { key: "Enter" });
    expect(book.cell(1, 0)).toBe("0012");
  });

  it("opens the filter menu of a header", () => {
    const book = mount({ celldata: [text(0, 0, "Name"), ...list.slice(1)] });
    book.change((ctx) => {
      ctx.luckysheet_filter_save = { row: [0, 1], column: [0, 0] } as any;
    });
    book.altDown();
    expect(book.read((ctx) => ctx.filterContextMenu as any)).toMatchObject({
      col: 0,
      startRow: 0,
      endRow: 1,
      startCol: 0,
      endCol: 0,
    });
    expect(book.one(".fortune-pick-list")).toBeNull();
  });

  it("opens the filter menu of a table header", () => {
    const book = mount({
      celldata: [text(0, 0, "h"), text(1, 0, "a"), text(2, 0, "b")],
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
    book.altDown();
    expect(book.read((ctx) => ctx.filterScope as any)).toMatchObject({
      table: "Table1",
    });
    expect(book.read((ctx) => ctx.filterContextMenu as any)).toMatchObject({
      col: 0,
      startRow: 0,
      endRow: 2,
    });
  });

  it("opens the list of a validated cell", () => {
    const book = mount({
      dataVerification: {
        "0_0": { type: "dropdown", value1: "a,b", type2: "false" },
      },
    });
    book.altDown();
    expect(book.read((ctx) => ctx.dataVerificationDropDownList!)).toBe(true);
  });

  it("and Shift+F10 on a button or tab are not for the grid", () => {
    const book = mount({ celldata: list });
    book.select({ row: [2, 2], column: [0, 0] });
    book.altDown(book.one("button#all-sheets"));
    expect(book.one(".fortune-pick-list")).toBeNull();
    book.key({ key: "F10", shiftKey: true }, book.tab("s1"));
    expect(book.one(".fortune-cell-menu")).toBeNull();
  });
});

describe("cell menu", () => {
  it("hides and shows rows of several areas, the selection stays", () => {
    const book = mount();
    const hidden = () =>
      Object.keys(book.read((c) => c.config.rowhidden ?? {}));
    book.select(row(1));
    book.pick("hide-row-hide");
    expect(hidden()).toEqual(["1"]);
    book.select(row(0));
    book.pick("hide-row-hide");
    expect(hidden()).toEqual(["0", "1"]);
    expect(book.api().getSelection()![0].row).toEqual([0, 0]);
    book.select(row(0), row(1));
    book.pick("hide-row-unhide");
    expect(hidden()).toEqual([]);
  });

  it("the grid keeps the keyboard after a note is deleted", () => {
    const book = mount({
      celldata: [text(0, 0, "a", { ps: { value: "note", isShow: false } })],
    });
    book.pick("delete-note");
    expect(document.activeElement).toBe(book.editor());
  });

  it("the letters of the paste options work", () => {
    const book = mount({ celldata: [text(0, 0, "a", { bl: 1 })] });
    book.pick("copy");
    book.select({ row: [3, 3], column: [0, 0] });
    fireEvent.keyDown(book.cellMenu().querySelector('[role="menuitem"]')!, {
      key: "v",
    });
    expect(book.cell(3, 0)).toBe("a");
    expect(book.api().getCellValue(3, 0, { type: "bl" })).toBeFalsy();
    expect(book.one(".fortune-cell-menu")).toBeNull();
  });
});

describe("Row Height…", () => {
  const type = (book: ReturnType<typeof mount>, value: string) => {
    const input = book.one("#fortune-row-size-input") as HTMLInputElement;
    fireEvent.change(input, { target: { value } });
    fireEvent.keyDown(input, { key: "Enter" });
  };

  it("0 hides the row, a height shows it again", () => {
    const book = mount();
    book.select(row(2));
    book.pick("set-row-height");
    type(book, "0");
    expect(book.read((ctx) => ctx.config.rowhidden!)).toEqual({ 2: 0 });
    book.select(row(2));
    book.pick("set-row-height");
    type(book, "30");
    expect(book.read((ctx) => ctx.config.rowhidden!)).toEqual({});
    expect(book.api().getRowHeight([2])).toEqual({ 2: 30 });
  });

  it("a wrong height is corrected in the dialog", () => {
    const book = mount();
    book.select(row(2));
    book.pick("set-row-height");
    type(book, "900");
    expect(book.one(".fortune-cellmenu-dialog-error").textContent).toContain(
      "545"
    );
    type(book, "40");
    expect(book.api().getRowHeight([2])).toEqual({ 2: 40 });
  });
});

describe("sheet tabs", () => {
  const typeText = (book: ReturnType<typeof mount>, value: string) => {
    fireEvent.keyDown(book.editor(), { key: "F2" });
    book.editor().innerHTML = value;
    book.editor().innerText = value;
  };

  it("a right-click on the active tab commits the entry", () => {
    const book = mount();
    typeText(book, "abc");
    fireEvent.contextMenu(book.tab("s1"));
    fireEvent.click(book.entry("insert"));
    expect(book.api().getAllSheets()).toHaveLength(4);
    expect(book.read((ctx) => ctx.luckysheetCellUpdate)).toEqual([]);
    expect(book.api().getCellValue(0, 0, { id: "s1" })).toBe("abc");
  });

  const group = (book: ReturnType<typeof mount>) =>
    book.change((ctx) => {
      ctx.groupedSheetIds = ["s1", "s2"];
    });
  const names = (book: ReturnType<typeof mount>) =>
    book
      .api()
      .getAllSheets()
      .slice()
      .sort((a, b) => Number(a.order) - Number(b.order))
      .map((s) => s.name);

  it("Move or Copy takes the group", () => {
    const book = mount();
    group(book);
    fireEvent.contextMenu(book.tab("s2"));
    expect(book.entry("protect").getAttribute("aria-disabled")).toBe("true");
    fireEvent.click(book.entry("move-or-copy"));
    const options = [...document.querySelectorAll('[role="option"]')];
    fireEvent.click(options[options.length - 1]);
    fireEvent.click(book.one("#fortune-move-copy-dialog .ts-btn--primary"));
    expect(names(book)).toEqual(["Sheet3", "Sheet1", "Sheet2"]);
  });

  it("copies the group as one undo step", () => {
    const book = mount();
    group(book);
    fireEvent.contextMenu(book.tab("s2"));
    fireEvent.click(book.entry("move-or-copy"));
    fireEvent.click(book.one("#fortune-move-copy"));
    const options = [...document.querySelectorAll('[role="option"]')];
    fireEvent.click(options[options.length - 1]);
    fireEvent.click(book.one("#fortune-move-copy-dialog .ts-btn--primary"));
    expect(names(book)).toEqual([
      "Sheet1",
      "Sheet2",
      "Sheet3",
      "Sheet1 (2)",
      "Sheet2 (2)",
    ]);
    act(() => book.api().handleUndo());
    expect(names(book)).toEqual(["Sheet1", "Sheet2", "Sheet3"]);
  });

  it("Unhide: the arrows move, Space picks, Enter is OK", () => {
    const book = mount();
    book.change((ctx) => {
      ctx.luckysheetfile[1].hide = 1;
      ctx.luckysheetfile[2].hide = 1;
    });
    fireEvent.contextMenu(book.tab("s1"));
    fireEvent.click(book.entry("unhide"));
    const options = [
      ...document.querySelectorAll<HTMLElement>('[role="option"]'),
    ];
    options[0].focus();
    fireEvent.keyDown(options[0], { key: "ArrowDown" });
    expect(document.activeElement).toBe(options[1]);
    fireEvent.keyDown(options[1], { key: " " });
    fireEvent.keyDown(options[1], { key: "Enter" });
    expect(
      book.read((ctx) => ctx.luckysheetfile.map((s) => s.hide ?? 0))
    ).toEqual([0, 0, 0]);
  });
});

describe("Find and Replace", () => {
  const find = { key: "f", code: "KeyF", ctrlKey: true };
  const replace = { key: "h", code: "KeyH", ctrlKey: true };

  it("Ctrl+F and Ctrl+H come back to the open dialog", () => {
    const book = mount({ celldata: [text(0, 0, "a")] });
    book.key(find);
    book.editor().focus();
    book.key(find);
    const box = book.one("#fortune-find-what");
    expect(document.activeElement).toBe(box);
    book.key(replace, box);
    expect(book.one("#fortune-replace-with")).toBeTruthy();
    expect(book.key(find, box)).toBe(false);
    expect(book.one("#fortune-replace-with")).toBeNull();
  });

  it("a command of the dialog commits the entry being typed", () => {
    const book = mount({
      celldata: [text(3, 0, "pear")],
    });
    book.key(find);
    fireEvent.change(book.one("#fortune-find-what"), {
      target: { value: "pear" },
    });
    book.key({ key: "F2" });
    book.editor().innerHTML = "abc";
    book.editor().innerText = "abc";
    fireEvent.click(book.one("#searchNextBtn"));
    expect(book.cell(0, 0)).toBe("abc");
    expect(book.read((ctx) => ctx.luckysheetCellUpdate)).toEqual([]);
    expect(book.api().getSelection()![0].row).toEqual([3, 3]);
  });

  it("Replace All reports what was replaced", async () => {
    const book = mount({
      celldata: [text(0, 0, "pear", { lo: 0 }), text(1, 0, "pear")],
    });
    book.change((ctx) => {
      protectSheet(ctx, "s1", {});
    });
    book.key(replace);
    fireEvent.change(book.one("#fortune-find-what"), {
      target: { value: "pear" },
    });
    fireEvent.change(book.one("#fortune-replace-with"), {
      target: { value: "plum" },
    });
    fireEvent.click(book.one("#replaceAllBtn"));
    await waitFor(() =>
      expect(book.one(".fortune-message-box").textContent).toContain("1")
    );
    expect([book.cell(0, 0), book.cell(1, 0)]).toEqual(["plum", "pear"]);
  });
});

it("Go To takes a defined name", () => {
  const book = mount();
  book.change((ctx) => {
    saveDefinedName(ctx, { name: "Items", refersTo: "=Sheet1!$A$4:$A$5" });
  });
  book.key({ key: "g", code: "KeyG", ctrlKey: true });
  const box = book.one("#fortune-goto-reference");
  fireEvent.change(box, { target: { value: "Items" } });
  fireEvent.keyDown(box, { key: "Enter" });
  expect(book.api().getSelection()![0].row).toEqual([3, 4]);
});

describe("Remove Duplicates", () => {
  const open = (book: ReturnType<typeof mount>) =>
    fireEvent.click(
      showRibbonItem(book.container, "remove-duplicates")!.querySelector(
        "button"
      )!
    );
  const ok = () => {
    const all = document.querySelectorAll<HTMLElement>(
      ".fortune-remove-duplicates .ts-btn--primary"
    );
    fireEvent.click(all[all.length - 1]);
  };

  it("counts only rows with data of a selected column", async () => {
    const book = mount({
      celldata: ["a", "b", "a"].map((v, r) => text(r, 0, v)),
    });
    book.select({ row: [0, 11], column: [0, 0], column_select: true });
    open(book);
    ok();
    await waitFor(() =>
      expect(book.one(".fortune-message-box").textContent).toMatch(/1\D+2/)
    );
    expect([0, 1, 2].map((r) => book.cell(r, 0))).toEqual(["a", "b", null]);
  });

  it("is not for several ranges", () => {
    const book = mount({
      celldata: ["a", "a"].map((v, r) => text(r, 0, v)),
    });
    book.select(
      { row: [0, 1], column: [0, 0] },
      { row: [0, 1], column: [2, 2] }
    );
    open(book);
    expect(document.querySelector(".fortune-rd-columns")).toBeNull();
    expect(document.querySelector('[role="dialog"]')).toBeTruthy();
  });
});
