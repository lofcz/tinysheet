import { act, fireEvent, render } from "@testing-library/react";
import { setRecalcBudget } from "@lofcz/tinysheet-core";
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

const cell = (r: number, c: number, v: any) => ({
  r,
  c,
  v: typeof v === "object" ? v : { v, m: String(v) },
});

function mount(sheets: any[], props: any = {}, strict = false) {
  const ref = React.createRef<WorkbookInstance>();
  const data = sheets.map((s, i) => ({
    name: `Sheet${i + 1}`,
    id: `s${i + 1}`,
    order: i,
    status: i === 0 ? 1 : 0,
    row: 10,
    column: 5,
    celldata: [],
    ...s,
  }));
  const element = (more: any = {}) => {
    const book = (
      <Workbook ref={ref} lang="en" data={data} {...props} {...more} />
    );
    return strict ? <React.StrictMode>{book}</React.StrictMode> : book;
  };
  const { container, rerender } = render(element());
  const one = (s: string) => container.querySelector(s) as HTMLElement;
  return {
    api: () => ref.current!,
    one,
    rerender: (more: any) => rerender(element(more)),
    apply: (...ops: any[]) => act(() => ref.current!.applyOp(ops)),
    column: (id = "s1") =>
      ref.current!.getSheet({ id }).data!.map((row) => row[0]?.v ?? null),
    select: (r: number, c: number) =>
      act(() => ref.current!.setSelection([{ row: [r, r], column: [c, c] }])),
    type: (text: string) => {
      const editor = one("#luckysheet-rich-text-editor");
      act(() => editor.focus());
      fireEvent.keyDown(editor, { key: "x", keyCode: 88 });
      editor.textContent = text;
      fireEvent.input(editor);
    },
    enter: () =>
      fireEvent.keyDown(one("#luckysheet-rich-text-editor"), {
        key: "Enter",
        keyCode: 13,
      }),
  };
}

const rowOp = (op: string, value: any, id = "s1") => ({
  op,
  id,
  path: [],
  value: { type: "row", id, ...value },
});
const insertAt = (index: number, id = "s1") =>
  rowOp("insertRowCol", { index, count: 1, direction: "lefttop" }, id);
const deleteAt = (start: number, id = "s1") =>
  rowOp("deleteRowCol", { start, end: start }, id);

describe("a change of another editor to a sheet not shown yet", () => {
  const sheets = [{}, { celldata: [cell(0, 0, "a"), cell(1, 0, "b")] }];
  it("keeps the other cells (cell)", () => {
    const { apply, column } = mount(sheets);
    apply({ op: "replace", id: "s2", path: ["data", 0, 0], value: { v: "n" } });
    expect(column("s2").slice(0, 3)).toEqual(["n", "b", null]);
  });
  it("keeps the other cells (added property)", () => {
    const { apply, column } = mount(sheets);
    apply({ op: "add", id: "s2", path: ["data", 0, 0, "bl"], value: 1 });
    expect(column("s2").slice(0, 3)).toEqual(["a", "b", null]);
  });
  it("keeps the other cells (row)", () => {
    const { apply, column } = mount(sheets);
    apply(insertAt(1, "s2"));
    expect(column("s2").slice(0, 3)).toEqual(["a", null, "b"]);
  });
});

describe("while a cell is edited", () => {
  const rows = [{ celldata: [0, 1, 2, 3, 4].map((r) => cell(r, 0, r)) }, {}];
  it("rows another editor inserts above take the entry along", () => {
    const view = mount(rows);
    view.select(3, 0);
    view.type("mine");
    view.apply(insertAt(1));
    view.enter();
    expect(view.column().slice(0, 6)).toEqual([0, null, 1, 2, "mine", 4]);
  });
  it("what is typed in the formula bar goes on after rows moved", () => {
    const view = mount(rows);
    view.select(3, 0);
    const bar = view.one("#luckysheet-functionbox-cell");
    act(() => bar.focus());
    bar.textContent = "mine";
    fireEvent.input(bar);
    view.apply(insertAt(1));
    expect(bar.textContent).toBe("mine");
    bar.textContent = "mine too";
    fireEvent.input(bar);
    fireEvent.keyDown(bar, { key: "Enter", keyCode: 13 });
    expect(view.column().slice(0, 6)).toEqual([0, null, 1, 2, "mine too", 4]);
  });
  it("rows another editor deletes above take the entry along", () => {
    const view = mount(rows);
    view.select(3, 0);
    view.type("mine");
    view.apply(deleteAt(1));
    view.enter();
    expect(view.column().slice(0, 5)).toEqual([0, 2, "mine", 4, null]);
  });
  it("a row another editor deletes takes the entry away", () => {
    const view = mount(rows);
    view.select(3, 0);
    view.type("mine");
    view.apply(deleteAt(3));
    view.enter();
    expect(view.column().slice(0, 5)).toEqual([0, 1, 2, 4, null]);
  });
  it.each([
    ["deletes", { op: "deleteSheet", id: "s1", path: [], value: { id: "s1" } }],
    ["hides", { op: "replace", id: "s1", path: ["hide"], value: 1 }],
  ])("a sheet another editor %s leaves the next one alone", (_n, op) => {
    const view = mount([rows[0], { celldata: [cell(3, 0, "keep")] }]);
    view.select(3, 0);
    view.type("mine");
    view.apply(op);
    view.enter();
    expect(view.column("s2")[3]).toBe("keep");
  });
  it("a workbook that becomes read-only takes nothing", () => {
    const view = mount(rows);
    view.select(3, 0);
    view.type("mine");
    view.rerender({ allowEdit: false });
    view.enter();
    expect(view.column()[3]).toBe(3);
  });
});

describe("undo after another editor's rows", () => {
  it.each([
    ["inserted", insertAt(1), [0, null, 1, 2]],
    ["deleted", deleteAt(1), [0, 2]],
  ])("%s changes no other cell", (_n, op, start) => {
    const view = mount([
      { celldata: [0, 1, 2, 3, 4].map((r) => cell(r, 0, r)) },
    ]);
    act(() => view.api().setCellValue(3, 0, "mine"));
    view.apply(op);
    act(() => view.api().handleUndo());
    const column = view.column();
    expect(column.slice(0, start.length)).toEqual(start);
    expect(["mine", 3]).toContain(column[start.length]);
    expect(column[start.length + 1]).toBe(4);
  });
});

it("without sheet tabs a sheet is shown with a selection of its own", () => {
  const view = mount([{ row: 50 }, { row: 5 }], { showSheetTabs: false });
  view.select(40, 0);
  act(() => view.api().activateSheet({ id: "s2" }));
  expect(view.api().getSelection()![0].row).toEqual([0, 0]);
});

describe("under StrictMode", () => {
  afterEach(() => setRecalcBudget(8));
  it("undo and redo are reported once", () => {
    const onOp = jest.fn();
    const view = mount([{}], { onOp }, true);
    act(() => view.api().setCellValue(0, 0, "a"));
    onOp.mockClear();
    act(() => view.api().handleUndo());
    expect(onOp).toHaveBeenCalledTimes(1);
    act(() => view.api().handleRedo());
    expect(onOp).toHaveBeenCalledTimes(2);
  });
  it("a long recalculation loses no value", async () => {
    const n = 200;
    const view = mount(
      [
        {
          row: n,
          celldata: Array.from({ length: n }, (_, r) =>
            cell(r, 1, { f: "=$A$1+" + r, v: r, m: String(r) })
          ),
          calcChain: Array.from({ length: n }, (_, r) => ({
            r,
            c: 1,
            id: "s1",
          })),
        },
      ],
      {},
      true
    );
    setRecalcBudget(0.0001);
    act(() => view.api().setCellValue(0, 0, 1000));
    // React carries out one slice per act()
    for (let i = 0; i < 30; i += 1) {
      // eslint-disable-next-line no-await-in-loop
      await act(() => new Promise((done) => setTimeout(done, 5)));
    }
    const data = view.api().getSheet().data!;
    expect(data.filter((row, r) => row[1]!.v !== 1000 + r)).toHaveLength(0);
  });
});
