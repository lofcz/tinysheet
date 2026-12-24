import { act, fireEvent, render } from "@testing-library/react";
import React from "react";
import { Context } from "@lofcz/tinysheet-core";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";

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

const typeInto = (book: ReturnType<typeof mount>, value: string) => {
  book.key({ key: value });
  book.editor().textContent = value;
  fireEvent.input(book.editor());
};
const selected = (book: ReturnType<typeof mount>) =>
  book.read((ctx) => [
    ctx.currentSheetId,
    ctx.luckysheet_select_save?.[0]?.row as any,
  ]);

beforeAll(() => {
  HTMLElement.prototype.scrollIntoView = () => {};
  Object.defineProperty(HTMLElement.prototype, "innerText", {
    configurable: true,
    get(this: HTMLElement) {
      return this.textContent;
    },
    set(this: HTMLElement, value: string) {
      this.textContent = value;
    },
  });
});

describe("Grouping sheets", () => {
  it.each(["ctrlKey", "shiftKey"])(
    "with %s enters what is typed on its own sheet",
    (modifier) => {
      const book = mount();
      typeInto(book, "x");
      fireEvent.click(book.tab("s2"), { [modifier]: true, detail: 1 });
      expect(document.activeElement).toBe(book.editor());
      book.key({ key: "Enter" });
      expect(book.read((ctx) => ctx.groupedSheetIds as any)).toEqual([
        "s1",
        "s2",
      ]);
      expect(
        book.read((ctx) =>
          ctx.luckysheetfile.map((s) => s.data?.[0]?.[0]?.v ?? null)
        )
      ).toEqual(["x", null, null]);
    }
  );

  it("Ctrl+drag copies the group as one undo step", () => {
    const book = mount();
    fireEvent.click(book.tab("s2"), { ctrlKey: true });
    const pointer = (type: string, target: any, init: any) =>
      fireEvent(
        target,
        Object.assign(new MouseEvent(type, { bubbles: true, ...init }), {
          pointerId: 1,
          pointerType: "mouse",
        })
      );
    const rects = Element.prototype.getClientRects;
    Element.prototype.getClientRects = () => [{}] as any;
    try {
      pointer("pointerdown", book.tab("s1"), { clientX: 0, button: 0 });
      pointer("pointermove", window, { clientX: 50 });
      pointer("pointerup", window, { clientX: 50, ctrlKey: true });
    } finally {
      Element.prototype.getClientRects = rects;
    }
    const names = () =>
      [...book.api().getAllSheets()]
        .sort((a, b) => Number(a.order) - Number(b.order))
        .map((s) => s.name);
    const before = ["Sheet1", "Sheet2", "Sheet3"];
    expect(names()).toEqual([...before, "Sheet1 (2)", "Sheet2 (2)"]);
    act(() => book.api().handleUndo());
    expect(names()).toEqual(before);
  });
});

it("a double-click on a tab does not rename while a formula is typed", () => {
  const book = mount();
  typeInto(book, "=");
  fireEvent.click(book.tab("s2"));
  fireEvent.click(book.tab("s2"));
  fireEvent.doubleClick(book.tab("s2"));
  expect(book.one(".luckysheet-sheets-item-editing")).toBeNull();
  expect(book.read((ctx) => ctx.luckysheetCellUpdate)).toEqual([0, 0]);
});

it("sheets keep their view when the tabs are hidden", () => {
  const book = mount({}, { showSheetTabs: false });
  book.select({ row: [5, 5], column: [3, 3] });
  book.key({ key: "PageDown", ctrlKey: true });
  expect(selected(book)).toEqual(["s2", [0, 0]]);
  book.key({ key: "PageUp", ctrlKey: true });
  expect(selected(book)).toEqual(["s1", [5, 5]]);
  book.key({ key: "g", ctrlKey: true });
  const reference = book.one("#fortune-goto-reference");
  fireEvent.change(reference, { target: { value: "Sheet2!C4" } });
  fireEvent.keyDown(reference, { key: "Enter" });
  expect(selected(book)).toEqual(["s2", [3, 3]]);
});

describe("Pick From Drop-down List", () => {
  const column = (n: number) => ({
    row: n + 2,
    celldata: Array.from({ length: n }, (_x, i) => text(i, 0, `t${i + 1000}`)),
  });
  const items = () => document.querySelectorAll(".fortune-pick-list-item");

  it("draws a part of a long list and reaches its end", () => {
    const book = mount(column(2000));
    book.select({ row: [2000, 2000], column: [0, 0] });
    book.altDown();
    expect(items().length).toBeLessThan(100);
    const list = book.one(".fortune-pick-list");
    fireEvent.keyDown(list, { key: "End" });
    expect(items()[items().length - 1].textContent).toBe("t2999");
    fireEvent.keyDown(list, { key: "Enter" });
    expect(book.cell(2000, 0)).toBe("t2999");
  });

  it("opens above a cell without room below it", () => {
    const rect = Element.prototype.getBoundingClientRect;
    const box = (width: number, height: number) =>
      ({
        left: 0,
        top: 0,
        right: width,
        bottom: height,
        width,
        height,
      }) as DOMRect;
    const offsetParent = Object.getOwnPropertyDescriptor(
      HTMLElement.prototype,
      "offsetParent"
    )!;
    Object.defineProperty(HTMLElement.prototype, "offsetParent", {
      configurable: true,
      get(this: HTMLElement) {
        return this.parentElement;
      },
    });
    Element.prototype.getBoundingClientRect = function get(this: Element) {
      return this.matches(".fortune-pick-list") ? box(80, 100) : box(600, 260);
    };
    try {
      const book = mount(column(10));
      book.select({ row: [10, 10], column: [0, 0] });
      book.altDown();
      const top = parseFloat(book.one(".fortune-pick-list").style.top);
      expect(top).toBeGreaterThanOrEqual(0);
      expect(top).toBeLessThanOrEqual(160);
    } finally {
      Element.prototype.getBoundingClientRect = rect;
      Object.defineProperty(
        HTMLElement.prototype,
        "offsetParent",
        offsetParent
      );
    }
  });
});

it("Find and Replace drops results whose cells were deleted", async () => {
  const book = mount({
    celldata: [text(8, 0, "needle"), text(1, 0, "needle")],
  });
  book.key({ key: "f", ctrlKey: true });
  fireEvent.change(book.one("#fortune-find-what"), {
    target: { value: "needle" },
  });
  fireEvent.click(book.one("#searchAllBtn"));
  const results = () => document.querySelectorAll(".boxItem");
  expect(results()).toHaveLength(2);
  act(() => book.api().deleteRowOrColumn("row", 4, 11, { id: "s1" }));
  fireEvent.click(results()[1]);
  expect(results()).toHaveLength(1);
  fireEvent.click(results()[0]);
  expect(selected(book)).toEqual(["s1", [1, 1]]);
});
