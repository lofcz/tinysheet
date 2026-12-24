import { act, fireEvent, render, waitFor } from "@testing-library/react";
import React from "react";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";
import { showRibbonItem } from "./ribbonHelpers";

Object.defineProperty(HTMLElement.prototype, "innerText", {
  configurable: true,
  get(this: HTMLElement) {
    return this.textContent;
  },
  set(this: HTMLElement, text: string) {
    this.textContent = text;
  },
});
HTMLElement.prototype.scrollIntoView = () => {};

const text = (r: number, c: number, v: any, more: any = {}) => ({
  r,
  c,
  v: { v, m: `${v}`, ct: { fa: "General", t: "g" }, ...more },
});

function mount(sheets: any[], props: any = {}) {
  const ref = React.createRef<WorkbookInstance>();
  const { container } = render(
    <Workbook
      ref={ref}
      lang="en"
      data={sheets.map((sheet, i) => ({
        name: `Sheet${i + 1}`,
        id: `s${i + 1}`,
        order: i,
        status: i === 0 ? 1 : 0,
        row: 30,
        column: 10,
        celldata: [],
        ...sheet,
      }))}
      {...props}
    />
  );
  const one = (s: string) => container.querySelector(s) as HTMLElement;
  const api = () => ref.current!;
  const select = (...cells: [number, number][]) =>
    act(() =>
      api().setSelection(
        cells.map(([r, c]) => ({ row: [r, r], column: [c, c] }))
      )
    );
  const value = (r: number, c: number, id = "s1") => {
    const cell = api().getSheet({ id }).data![r][c];
    return cell?.f ?? cell?.v ?? null;
  };
  return { container, one, api, select, value };
}

const CELL = "#luckysheet-rich-text-editor";
const BAR = "#luckysheet-functionbox-cell";

/** Text arrives; `key`: the key pressed before it, if any. */
function enter(el: HTMLElement, content: string, key?: any) {
  act(() => el.focus());
  if (key) fireEvent.keyDown(el, key);
  el.textContent = content;
  fireEvent.input(el);
}

describe("a formula being pointed at another sheet is entered on its own", () => {
  const point = async (formula: string) => {
    const view = mount([{}, { celldata: [text(3, 3, "keep")] }]);
    view.select([3, 3]);
    fireEvent.keyDown(view.one(".fortune-container"), {
      key: "F2",
      keyCode: 113,
    });
    enter(view.one(CELL), formula, { key: "=", keyCode: 187 });
    fireEvent.click(view.one('[data-sheet-id="s2"]'));
    return view;
  };

  it("by the button that adds a sheet", async () => {
    const view = await point("=1+1");
    fireEvent.click(view.one(".fortune-sheettab-add"));
    await waitFor(() => expect(view.api().getAllSheets()).toHaveLength(3));
    expect(view.value(3, 3)).toBe("=1+1");
    expect(view.value(3, 3, "s2")).toBe("keep");
  });

  it("by the list of sheets", async () => {
    const view = await point("=1+1");
    fireEvent.mouseDown(
      view.container.querySelectorAll(".fortune-sheettab-nav-button")[0],
      { button: 0 }
    );
    await waitFor(() =>
      expect(view.one(".fortune-sheet-list-item")).not.toBeNull()
    );
    fireEvent.click(view.one(".fortune-sheet-list-item"));
    expect(view.value(3, 3)).toBe("=1+1");
    expect(view.value(3, 3, "s2")).toBe("keep");
  });

  it("by Find Next, with its missing parenthesis", async () => {
    const view = await point("=SUM(1,2");
    act(() =>
      view.api().setContext((ctx) => {
        ctx.showSearch = true;
      })
    );
    fireEvent.change(view.one("#fortune-find-what"), {
      target: { value: "keep" },
    });
    fireEvent.click(view.one("#searchNextBtn"));
    expect(view.value(3, 3)).toBe("=SUM(1,2)");
    expect(view.value(3, 3, "s2")).toBe("keep");
  });
});

describe("the formula bar", () => {
  const edit = (cell: any = text(3, 3, "old")) => {
    const view = mount([{ celldata: [cell] }, {}]);
    view.select([3, 3]);
    return view;
  };
  const leave = (view: ReturnType<typeof mount>) =>
    fireEvent.click(view.one('[data-sheet-id="s2"]'), { detail: 1 });

  it.each([
    ["no key", undefined],
    ["End", { key: "End", keyCode: 35 }],
    ["an arrow", { key: "ArrowLeft", keyCode: 37 }],
  ])("takes text that arrives after %s", (_name, key) => {
    const view = edit();
    enter(view.one(BAR), "dictated", key);
    expect(view.one(CELL).textContent).toBe("dictated");
    leave(view);
    expect(view.value(3, 3)).toBe("dictated");
  });

  const wrapText = (view: ReturnType<typeof mount>) => {
    const button = showRibbonItem(view.container, "text-wrap")!.querySelector(
      "button"
    )!;
    fireEvent.pointerDown(button);
    fireEvent.click(button, { detail: 1 });
  };

  it("enters it before a command of the ribbon", () => {
    const view = edit();
    enter(view.one(BAR), "dictated");
    wrapText(view);
    expect(view.value(3, 3)).toBe("dictated");
  });

  it("takes a formula typed through an input method", () => {
    const view = edit();
    const key = { key: "Process", keyCode: 229 };
    enter(view.one(BAR), "=", key);
    enter(view.one(BAR), "=1+2", key);
    wrapText(view);
    expect(view.value(3, 3)).toBe("=1+2");
  });

  it("changes rich text and keeps its formats", () => {
    const view = edit({
      r: 3,
      c: 3,
      v: {
        ct: {
          fa: "General",
          t: "inlineStr",
          s: [
            { v: "bold", bl: 1 },
            { v: " plain", bl: 0 },
          ],
        },
      },
    });
    enter(view.one(BAR), "bolder plain", { key: "e", keyCode: 69 });
    leave(view);
    const { ct } = view.api().getSheet({ id: "s1" }).data![3][3]!;
    expect(ct!.s.map((run: any) => [run.v, run.bl ?? 0])).toEqual([
      ["bolder", 1],
      [" plain", 0],
    ]);
  });
});

it("the formula bar shows text the cell gets after an arrow key", () => {
  const view = mount([{ celldata: [text(3, 3, "old")] }]);
  view.select([3, 3]);
  fireEvent.keyDown(view.one(".fortune-container"), {
    key: "F2",
    keyCode: 113,
  });
  enter(view.one(CELL), "dictated", { key: "ArrowLeft", keyCode: 37 });
  expect(view.one(BAR).textContent).toBe("dictated");
});

it("a cell can be edited once its row is shown again", () => {
  const view = mount([{ config: { rowhidden: { 3: 0 } } }]);
  view.select([3, 3]);
  const editable = () => view.one(CELL).getAttribute("contenteditable");
  expect(editable()).toBe("false");
  act(() => view.api().showRowOrColumn(["3"], "row"));
  expect(editable()).toBe("true");
});

it("a cell formatted as text takes an unfinished formula as it is", () => {
  const cell = text(3, 3, "old");
  cell.v.ct = { fa: "@", t: "s" };
  const view = mount([{ celldata: [cell] }]);
  const type = () => {
    view.select([3, 3]);
    enter(view.one(BAR), "=sum(1", { key: "1", keyCode: 49 });
  };
  type();
  fireEvent.click(view.one(".fortune-fx-enter"));
  expect(view.value(3, 3)).toBe("=sum(1");
  view.select([4, 4]);
  act(() => view.api().setCellValue(3, 3, "old"));
  type();
  const wrap = showRibbonItem(view.container, "text-wrap")!.querySelector(
    "button"
  )!;
  fireEvent.pointerDown(wrap);
  fireEvent.click(wrap, { detail: 1 });
  expect(view.value(3, 3)).toBe("=sum(1");
});

it("showing a hidden sheet from the list enters what is typed first", async () => {
  const view = mount([
    { celldata: [text(3, 3, "old")] },
    { hide: 1, celldata: [text(3, 3, "keep")] },
  ]);
  view.select([3, 3]);
  enter(view.one(BAR), "new", { key: "w", keyCode: 87 });
  fireEvent.mouseDown(
    view.container.querySelectorAll(".fortune-sheettab-nav-button")[0],
    { button: 0 }
  );
  await waitFor(() =>
    expect(view.one(".fortune-sheet-list-item-hidden")).not.toBeNull()
  );
  fireEvent.click(view.one(".fortune-sheet-list-item-hidden"));
  expect(view.api().getSheet().id).toBe("s2");
  fireEvent.click(view.one('[data-sheet-id="s1"]'), { detail: 1 });
  expect(view.value(3, 3)).toBe("new");
  expect(view.value(3, 3, "s2")).toBe("keep");
});
