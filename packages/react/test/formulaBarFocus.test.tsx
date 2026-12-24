import { act, fireEvent, render } from "@testing-library/react";
import React from "react";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";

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

const f2 = (view: ReturnType<typeof mount>) =>
  fireEvent.keyDown(view.one(".fortune-container"), {
    key: "F2",
    keyCode: 113,
  });
const picture = {
  id: "p",
  src: "data:image/png;base64,AA==",
  left: 200,
  top: 200,
  width: 20,
  height: 20,
};
const wait = (ms = 0) =>
  act(
    () =>
      new Promise<void>((r) => {
        setTimeout(r, ms);
      })
  );

describe("the formula bar getting the focus", () => {
  it("edits no cell while a picture is selected", () => {
    const view = mount([{ celldata: [text(3, 3, "old")], images: [picture] }]);
    view.select([3, 3]);
    fireEvent.click(view.one("#p"));
    act(() => view.one(BAR).focus());
    let update: any;
    act(() =>
      view.api().setContext((ctx) => {
        update = [...ctx.luckysheetCellUpdate];
      })
    );
    expect(update).toEqual([]);
  });

  it("goes on with a formula pointed at another sheet", () => {
    const view = mount([{}, { celldata: [text(1, 1, "keep")] }]);
    view.select([3, 3]);
    f2(view);
    enter(view.one(CELL), "=1+1", { key: "=", keyCode: 187 });
    fireEvent.click(view.one('[data-sheet-id="s2"]'));
    act(() => view.one(BAR).focus());
    fireEvent.click(view.one(".fortune-fx-enter"));
    expect(view.value(3, 3)).toBe("=1+1");
    expect(view.api().getSheet({ id: "s2" }).celldata).toHaveLength(1);
  });

  it("keeps what was typed over a spilled value", async () => {
    const view = mount([{}]);
    act(() => view.api().setCellValue(0, 0, "=SEQUENCE(3)"));
    view.select([1, 0]);
    expect(view.one(BAR).textContent).toBe("=SEQUENCE(3)");
    fireEvent.keyDown(view.one(CELL), { key: "5", keyCode: 53 });
    enter(view.one(CELL), "55");
    act(() => view.one(BAR).focus());
    expect(view.one(BAR).textContent).toBe("55");
  });

  it("does not take the caret from the next edit", async () => {
    const view = mount([{ celldata: [text(3, 3, "old")] }]);
    view.select([3, 3]);
    f2(view);
    await wait();
    act(() => view.one(BAR).focus());
    fireEvent.keyDown(view.one(BAR), { key: "Escape", keyCode: 27 });
    window.getSelection()!.removeAllRanges();
    f2(view);
    await wait(5);
    expect(view.one(CELL).contains(window.getSelection()!.anchorNode)).toBe(
      true
    );
  });
});

const ctrlZ = { key: "z", keyCode: 90, ctrlKey: true };

it("undo in an edit begun with F2 ends at the cell's content", async () => {
  const view = mount([{ celldata: [text(3, 3, "old")] }]);
  view.select([3, 3]);
  const cell = view.one(CELL);
  act(() => cell.focus());
  fireEvent.keyDown(cell, { key: "Shift", keyCode: 16 });
  fireEvent.keyDown(cell, { key: "F2", keyCode: 113 });
  await wait(5);
  fireEvent.keyUp(cell, { key: "F2", keyCode: 113 });
  expect(cell.textContent).toBe("old");
  fireEvent.keyDown(cell, ctrlZ);
  expect(cell.textContent).toBe("old");
  fireEvent.keyDown(cell, { key: "x", keyCode: 88 });
  enter(cell, "oldx");
  fireEvent.keyUp(cell, { key: "x", keyCode: 88 });
  fireEvent.keyDown(cell, ctrlZ);
  fireEvent.keyDown(cell, ctrlZ);
  expect(cell.textContent).toBe("old");
  fireEvent.keyDown(cell, { ...ctrlZ, key: "y", keyCode: 89 });
  expect(cell.textContent).toBe("oldx");
});

it("undo in rich text keeps its formats", async () => {
  const s = [
    { v: "bold", bl: 1 },
    { v: " plain", bl: 0 },
  ];
  const view = mount([
    {
      celldata: [
        { r: 3, c: 3, v: { ct: { fa: "General", t: "inlineStr", s } } },
      ],
    },
  ]);
  view.select([3, 3]);
  const cell = view.one(CELL);
  act(() => cell.focus());
  fireEvent.keyDown(cell, { key: "F2", keyCode: 113 });
  await wait(5);
  const html = cell.innerHTML;
  fireEvent.keyDown(cell, { key: "x", keyCode: 88 });
  cell.lastElementChild!.textContent += "x";
  fireEvent.input(cell);
  fireEvent.keyUp(cell, { key: "x", keyCode: 88 });
  fireEvent.keyDown(cell, ctrlZ);
  expect(cell.innerHTML).toBe(html);
});

it("a formula pointed at a protected sheet can be entered with the button", () => {
  const view = mount([
    {},
    {
      config: {
        authority: { sheet: 1, selectLockedCells: 1, selectunLockedCells: 1 },
      },
    },
  ]);
  view.select([3, 3]);
  f2(view);
  enter(view.one(CELL), "=1+1", { key: "=", keyCode: 187 });
  fireEvent.click(view.one('[data-sheet-id="s2"]'));
  expect(view.api().getSheet().id).toBe("s2");
  fireEvent.click(view.one(".fortune-fx-enter"));
  expect(view.value(3, 3)).toBe("=1+1");
});

it("undo in the formula bar undoes rich text in the cell, too", async () => {
  const s = [
    { v: "bold", bl: 1 },
    { v: " plain", bl: 0 },
  ];
  const view = mount([
    {
      celldata: [
        { r: 3, c: 3, v: { ct: { fa: "General", t: "inlineStr", s } } },
      ],
    },
  ]);
  view.select([3, 3]);
  const bar = view.one(BAR);
  act(() => bar.focus());
  await wait(5);
  fireEvent.keyDown(bar, { key: "x", keyCode: 88 });
  enter(bar, "bold plainx");
  fireEvent.keyUp(bar, { key: "x", keyCode: 88 });
  expect(view.one(CELL).textContent).toBe("bold plainx");
  fireEvent.keyDown(bar, ctrlZ);
  expect(bar.textContent).toBe("bold plain");
  expect(view.one(CELL).textContent).toBe("bold plain");
  expect(view.one(CELL).children).toHaveLength(2);
});
