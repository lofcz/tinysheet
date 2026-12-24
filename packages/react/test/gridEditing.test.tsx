import { act, fireEvent, render, waitFor } from "@testing-library/react";
import React from "react";
import { selectionCache, setRecalcBudget } from "@lofcz/tinysheet-core";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";

// jsdom has no innerText
Object.defineProperty(HTMLElement.prototype, "innerText", {
  configurable: true,
  get(this: HTMLElement) {
    return this.textContent;
  },
  set(this: HTMLElement, text: string) {
    this.textContent = text;
  },
});

const cell = (r: number, c: number, v: any) => ({
  r,
  c,
  v: typeof v === "object" ? v : { v, m: String(v) },
});

function mount(sheets: any[], props: any = {}) {
  const ref = React.createRef<WorkbookInstance>();
  const book = (more: any = {}) => (
    <Workbook
      ref={ref}
      lang="en"
      data={sheets.map((s, i) => ({
        name: `Sheet${i + 1}`,
        id: `s${i + 1}`,
        order: i,
        status: i === 0 ? 1 : 0,
        row: 10,
        column: 5,
        ...s,
      }))}
      {...props}
      {...more}
    />
  );
  const { container, rerender } = render(book());
  const one = (s: string) => container.querySelector(s) as HTMLElement;
  const type = (el: HTMLElement, text: string, init: any = {}) => {
    fireEvent.keyDown(el, { key: "a", keyCode: 65 });
    el.textContent = text;
    fireEvent.input(el, init);
  };
  const select = (...cells: [number, number][]) =>
    act(() => {
      ref.current!.setSelection(
        cells.map(([r, c]) => ({ row: [r, r], column: [c, c] }))
      );
    });
  select([0, 0]);
  return {
    api: () => ref.current!,
    rerender: (more: any) => rerender(book(more)),
    one,
    type,
    select,
    cellEditor: one("#luckysheet-rich-text-editor"),
    bar: one("#luckysheet-functionbox-cell"),
    nameBox: one('input[aria-label="Name Box"]') as HTMLInputElement,
    edit: () =>
      fireEvent.keyDown(one(".fortune-container"), { key: "F2", keyCode: 113 }),
    editing: () => one(".luckysheet-input-box")?.style.display !== "none",
    selected: () =>
      ref.current!.getSelection()!.map((s) => [...s.row, ...s.column]),
  };
}

const goTo = (nameBox: HTMLInputElement, text: string) => {
  fireEvent.focus(nameBox);
  fireEvent.change(nameBox, { target: { value: text } });
  fireEvent.keyDown(nameBox, { key: "Enter", keyCode: 13 });
};

describe("formula bar", () => {
  it("shows the active cell of several selected ranges", () => {
    const { bar, select } = mount([
      { celldata: [cell(0, 0, "abc"), cell(2, 2, 5)] },
    ]);
    expect(bar.textContent).toBe("abc");
    select([0, 0], [2, 2]);
    expect(bar.textContent).toBe("5");
  });

  it("shows the same character typed into two cells", async () => {
    const { bar, cellEditor, type, select } = mount([{}]);
    type(cellEditor, "1");
    await waitFor(() => expect(bar.textContent).toBe("1"));
    fireEvent.keyDown(cellEditor, { key: "Enter", keyCode: 13 });
    select([3, 3]);
    expect(bar.textContent).toBe("");
    type(cellEditor, "1");
    expect(bar.textContent).toBe("1");
  });
});

it("a hidden formula is not shown by F2", async () => {
  const { cellEditor, edit } = mount([
    {
      celldata: [cell(0, 0, { v: 3, m: "3", f: "=1+2", lo: 0, hi: 1 })],
      config: { authority: { sheet: 1 } },
    },
  ]);
  edit();
  await new Promise((done) => setTimeout(done, 20));
  expect(cellEditor.textContent).toBe("");
});

describe("an open cell edit", () => {
  const start = async (extra: any = {}) => {
    const book = mount([{ celldata: [cell(0, 0, "a")], ...extra }]);
    book.edit();
    await waitFor(() => expect(book.cellEditor.textContent).toBe("a"));
    book.type(book.cellEditor, "typed");
    return book;
  };

  it("is entered by the Select All corner", async () => {
    const { api, one, selected } = await start();
    fireEvent.click(one(".fortune-left-top"));
    expect(api().getCellValue(0, 0)).toBe("typed");
    expect(selected()).toEqual([[0, 9, 0, 4]]);
  });

  it("is entered by the Name Box", async () => {
    const { api, nameBox, selected } = await start();
    goTo(nameBox, "C5");
    expect(api().getCellValue(0, 0)).toBe("typed");
    expect(selected()).toEqual([[4, 4, 2, 2]]);
  });
});

describe("Name Box", () => {
  it("does not show hidden sheets", () => {
    const { api, nameBox } = mount([{}, { hide: 1 }]);
    goTo(nameBox, "Sheet2!A1");
    expect(api().getSheet().id).toBe("s1");
  });

  it("defines no name in a read-only workbook", () => {
    const onOp = jest.fn();
    const { nameBox } = mount([{}], { allowEdit: false, onOp });
    onOp.mockClear();
    goTo(nameBox, "Foo");
    expect(onOp).not.toHaveBeenCalled();
  });
});

describe("AutoComplete", () => {
  const apple = () => {
    const book = mount([{ celldata: [cell(0, 0, "Apple")] }]);
    book.select([1, 0]);
    book.edit();
    return book;
  };
  const accepted = (one: (s: string) => HTMLElement) =>
    one('.fortune-autocomplete-list [aria-selected="true"]')?.textContent;

  it("is rejected by deleting text", () => {
    const { cellEditor, type, one } = apple();
    type(cellEditor, "App");
    expect(accepted(one)).toBe("Apple");
    type(cellEditor, "Ap", { inputType: "deleteContentBackward" });
    expect(accepted(one)).toBeUndefined();
  });

  it("keeps the selection frame after a click", () => {
    const { api, cellEditor, type, one } = apple();
    type(cellEditor, "App");
    fireEvent.click(one(".fortune-autocomplete-list [role=option]"));
    expect(api().getCellValue(1, 0)).toBe("Apple");
    expect(api().getSelection()).toEqual([{ row: [1, 1], column: [0, 0] }]);
    const frame = one(".luckysheet-cell-selected");
    expect(parseFloat(frame.style.width)).toBeGreaterThan(0);
  });
});

describe("pasting a table past the last row", () => {
  const paste = (props: any, extra: any = {}) => {
    const onOp = jest.fn();
    const book = mount([{ ...extra }], { onOp, ...props });
    book.select([9, 0]);
    onOp.mockClear();
    book.cellEditor.focus();
    selectionCache.isPasteAction = true;
    const event: any = new Event("paste", { bubbles: true, cancelable: true });
    event.clipboardData = {
      files: [],
      items: [],
      getData: (type: string) =>
        type === "text/html"
          ? "<table><tr><td>1</td></tr><tr><td>2</td></tr></table>"
          : "",
    };
    act(() => {
      document.dispatchEvent(event);
    });
    selectionCache.isPasteAction = false;
    return { ...book, onOp };
  };

  it("adds the rows", () => {
    const { api } = paste({});
    expect(api().getSheet().row).toBe(11);
    expect(api().getCellValue(10, 0)).toBe(2);
  });

  it("adds none in a read-only workbook", () => {
    const { onOp } = paste({ allowEdit: false });
    expect(onOp).not.toHaveBeenCalled();
  });

  it("changes nothing after a read-only last row", () => {
    const { api, one } = paste({}, { config: { rowReadOnly: { 9: 1 } } });
    expect(one(".fortune-container")).not.toBeNull();
    expect(api().getCellValue(9, 0)).toBeNull();
  });
});

describe("ops of others", () => {
  it("a filter of another sheet stays there", () => {
    const { api, one } = mount([{}, {}]);
    const range = { row: [0, 5], column: [0, 2] };
    act(() => {
      api().applyOp([
        { op: "replace", id: "s2", path: ["filter_select"], value: range },
      ]);
      api().applyOp([
        { op: "replace", id: "s1", path: ["data", 0, 0], value: { v: 1 } },
      ]);
    });
    expect(one(".luckysheet-filter-options")).toBeNull();
  });

  it("hiding the last visible sheet keeps it shown", () => {
    const { api } = mount([{}, { hide: 1 }]);
    act(() => {
      api().applyOp([{ op: "replace", id: "s1", path: ["hide"], value: 1 }]);
    });
    expect(api().getSheet().id).toBe("s1");
  });
});

it("a sliced recalculation ends though the host passes a new onOp each time", async () => {
  setRecalcBudget(0.0001);
  try {
    const count = 100;
    const { api, rerender } = mount([
      {
        row: count,
        celldata: Array.from({ length: count }, (_, r) =>
          cell(r, 0, r === 0 ? 1 : { v: 1, m: "1", f: `=A${r}+0` })
        ),
        calcChain: Array.from({ length: count - 1 }, (_, i) => ({
          r: i + 1,
          c: 0,
          id: "s1",
        })),
      },
    ]);
    act(() => api().setCellValue(0, 0, 7));
    for (let i = 0; i < 5; i += 1) rerender({ onOp: () => {} });
    await waitFor(
      () => expect(api().getSheet().data![count - 1][0]!.v).toBe(7),
      {
        timeout: 20000,
      }
    );
  } finally {
    setRecalcBudget(8);
  }
}, 30000);
