import { act, fireEvent, render, waitFor } from "@testing-library/react";
import { selectionCache } from "@lofcz/tinysheet-core";
import { original } from "immer";
import React, { useState } from "react";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";

const cell = (r: number, c: number, v: any) => ({
  r,
  c,
  v: typeof v === "object" ? v : { v, m: String(v) },
});

const book = (sheets: any[]) =>
  sheets.map((s, i) => ({
    name: `Sheet${i + 1}`,
    id: `s${i + 1}`,
    order: i,
    status: i === 0 ? 1 : 0,
    row: 10,
    column: 5,
    celldata: [],
    ...s,
  }));

function mount(sheets: any[] = [{}, {}], props: any = {}) {
  const ref = React.createRef<WorkbookInstance>();
  const data = book(sheets);
  const element = (more: any = {}) => (
    <Workbook ref={ref} lang="en" data={data} {...props} {...more} />
  );
  const { container, rerender } = render(element());
  const read = <T,>(pick: (ctx: any) => T) => {
    let out: T;
    act(() =>
      ref.current!.setContext((ctx) => {
        out = structuredClone(pick(original(ctx)));
      })
    );
    return out!;
  };
  return {
    api: () => ref.current!,
    one: (s: string) => container.querySelector(s) as HTMLElement,
    all: (s: string) => Array.from(container.querySelectorAll(s)),
    rerender: (more: any) => rerender(element(more)),
    read,
  };
}

describe("changes of another editor", () => {
  it("to the shown sheet's settings are shown and kept", () => {
    const { api, read } = mount([
      { config: { columnlen: { 0: 200 } } },
      { config: {} },
    ]);
    act(() =>
      api().applyOp([
        { op: "add", id: "s1", path: ["config", "columnlen", 1], value: 300 },
        { op: "add", id: "s1", path: ["config", "rowhidden"], value: { 3: 0 } },
      ])
    );
    expect(read((ctx) => ctx.config.columnlen[1])).toBe(300);
    expect(read((ctx) => ctx.config.rowhidden[3])).toBe(0);
    act(() => api().setRowHeight({ 2: 50 }));
    act(() => api().hideRowOrColumn(["5"], "row"));
    const { config } = api().getSheet();
    expect(config!.columnlen).toEqual({ 0: 200, 1: 300 });
    expect(config!.rowhidden).toEqual({ 3: 0, 5: 0 });
  });

  it("to a sheet that is gone do nothing", () => {
    const { api, read } = mount([{ config: { columnlen: { 0: 200 } } }]);
    act(() =>
      api().applyOp([
        { op: "replace", id: "gone", path: ["config"], value: {} },
        { op: "replace", id: "gone", path: ["name"], value: "x" },
      ])
    );
    expect(read((ctx) => ctx.config.columnlen)).toEqual({ 0: 200 });
    expect(read((ctx) => ctx.name)).toBeUndefined();
  });

  it("add and delete sheets in a read-only workbook", () => {
    const { api, read } = mount([{}, {}], { allowEdit: false });
    const names = () =>
      api()
        .getAllSheets()
        .map((s) => s.name);
    act(() =>
      api().applyOp([
        {
          op: "addSheet",
          id: "s3",
          path: [],
          value: {
            id: "s3",
            name: "Sheet3",
            order: 2,
            celldata: [cell(0, 0, "x")],
          },
        },
      ])
    );
    expect(names()).toEqual(["Sheet1", "Sheet2", "Sheet3"]);
    expect(api().getCellValue(0, 0, { id: "s3" })).toBe("x");
    act(() =>
      api().applyOp([
        { op: "deleteSheet", id: "s2", path: [], value: { id: "s2" } },
      ])
    );
    expect(names()).toEqual(["Sheet1", "Sheet3"]);
    expect(read((ctx) => ctx.allowEdit)).toBe(false);
  });
});

describe("batchCallApis", () => {
  it("takes the arguments of the methods and recalculates", () => {
    const { api } = mount([
      {
        celldata: [cell(0, 1, { f: "=A1*2", v: 0, m: "0" })],
        calcChain: [{ r: 0, c: 1, id: "s1" }],
      },
      {},
    ]);
    act(() =>
      api().batchCallApis([
        { name: "setCellValue", args: [0, 0, 5] },
        { name: "setCellValue", args: [0, 0, "two", { id: "s2" }] },
        {
          name: "setCellValuesByRange",
          args: [[["a", "b"]], { row: [1, 1], column: [0, 1] }, { id: "s2" }],
        },
        { name: "addSheet", args: ["s3"] },
      ])
    );
    expect(api().getCellValue(0, 0)).toBe(5);
    expect(api().getCellValue(0, 1)).toBe(10);
    expect(api().getCellValue(0, 0, { id: "s2" })).toBe("two");
    expect(api().getCellValue(1, 1, { id: "s2" })).toBe("b");
    expect(
      api()
        .getAllSheets()
        .map((s) => s.id)
    ).toEqual(["s1", "s2", "s3"]);
  });

  it("writes to a sheet of the same batch", () => {
    const { api } = mount();
    act(() =>
      api().batchCallApis([
        { name: "addSheet", args: ["s3"] },
        { name: "setCellValue", args: [0, 0, 5, { id: "s3" }] },
      ])
    );
    expect(api().getCellValue(0, 0, { id: "s3" })).toBe(5);
  });

  it("goes on after a call that cannot be carried out", () => {
    const error = jest.spyOn(console, "error").mockImplementation(() => {});
    try {
      const { api } = mount();
      act(() =>
        api().batchCallApis([
          { name: "setCellValue", args: [0, 0, 1] },
          { name: "setCellValue", args: [0, 0, 2, { id: "gone" }] },
          { name: "setCellValue", args: [1, 0, 3] },
        ])
      );
      expect([api().getCellValue(0, 0), api().getCellValue(1, 0)]).toEqual([
        1, 3,
      ]);
      expect(() =>
        api().batchCallApis([{ name: "setCellValue", args: [null, 0, 1] }])
      ).toThrow("cannot be null");
    } finally {
      error.mockRestore();
    }
  });

  it("still takes a cell input before the options", () => {
    const { api } = mount();
    act(() =>
      api().batchCallApis([
        { name: "setCellValue", args: [0, 0, 5, null, { id: "s2" }] },
      ])
    );
    expect(api().getCellValue(0, 0, { id: "s2" })).toBe(5);
  });
});

it("cells of a sheet not shown yet are read and written at once", async () => {
  const ref = React.createRef<WorkbookInstance>();
  render(
    <Workbook
      ref={ref}
      lang="en"
      data={book([{}, { celldata: [cell(0, 0, "a"), cell(1, 0, "b")] }])}
    />
  );
  const at = (r: number) => ref.current!.getCellValue(r, 0, { id: "s2" });
  expect(at(1)).toBe("b");
  act(() => ref.current!.setCellValue(0, 0, "new", { id: "s2" }));
  expect([at(0), at(1)]).toEqual(["new", "b"]);
  act(() => {
    ref.current!.addSheet("s3");
    ref.current!.setCellValue(0, 0, "x", { id: "s3" });
  });
  expect(ref.current!.getCellValue(0, 0, { id: "s3" })).toBe("x");
  act(() => ref.current!.handleUndo());
  act(() => ref.current!.handleUndo());
  act(() => ref.current!.handleUndo());
  expect([at(0), at(1)]).toEqual(["a", "b"]);
});

describe("a call that cannot be carried out", () => {
  const calls: [string, (api: WorkbookInstance) => void][] = [
    ["a deleted sheet", (api) => api.setCellValue(0, 0, 1, { id: "gone" })],
    ["its format", (api) => api.setCellFormat(0, 0, "bl", 1, { id: "gone" })],
    ["a row past the sheet", (api) => api.setCellValue(500, 0, 1)],
    ["its format", (api) => api.setCellFormat(500, 0, "bl", 1)],
    [
      "a range past the sheet",
      (api) =>
        api.setCellValuesByRange([[1], [2]], { row: [9, 10], column: [0, 0] }),
    ],
    [
      "data of another size",
      (api) =>
        api.setCellValuesByRange([[1, 2]], { row: [0, 0], column: [0, 0] }),
    ],
    ["calculating a deleted sheet", (api) => api.calculateFormula("gone")],
    [
      "calculating past the sheet",
      (api) => api.calculateFormula("s1", { row: [0, 500], column: [0, 500] }),
    ],
    [
      "a wrong type",
      (api) => api.insertRowOrColumn("diagonal" as any, 0, 1, "lefttop"),
    ],
  ];
  it.each(calls)("(%s) leaves the workbook as it was", (_name, call) => {
    const error = jest.spyOn(console, "error").mockImplementation(() => {});
    try {
      const { api, one } = mount();
      act(() => {
        try {
          call(api());
        } catch (e) {
          // told directly
        }
      });
      expect(one(".fortune-container")).not.toBeNull();
      expect(api().getCellValue(0, 0)).toBe(null);
      expect(api().getCellValue(9, 0)).toBe(null);
      act(() => api().setCellValue(0, 0, "on"));
      expect(api().getCellValue(0, 0)).toBe("on");
    } finally {
      error.mockRestore();
    }
  });

  it("reading past the sheet gives null", () => {
    const { api } = mount();
    expect(api().getCellValue(500, 500)).toBe(null);
  });
});

describe("undo in a read-only workbook", () => {
  const edited = () => {
    const view = mount();
    act(() => view.api().setCellValue(0, 0, "a"));
    act(() => view.api().setCellValue(0, 0, "b"));
    act(() => view.api().handleUndo());
    view.rerender({ allowEdit: false });
    return view;
  };
  const press = (el: HTMLElement, key: string, init = {}) =>
    fireEvent.keyDown(el, {
      key,
      keyCode: key.toUpperCase().charCodeAt(0),
      ctrlKey: true,
      ...init,
    });

  it("is not on the keyboard", () => {
    const { api, one } = edited();
    press(one(".fortune-container"), "z");
    expect(api().getCellValue(0, 0)).toBe("a");
    press(one(".fortune-container"), "y");
    press(one(".fortune-container"), "z", { shiftKey: true });
    expect(api().getCellValue(0, 0)).toBe("a");
  });

  it("is not in the ribbon", () => {
    const { one, rerender } = edited();
    const button = (name: string) =>
      one(`button[aria-label^="${name}"]`) as HTMLButtonElement;
    expect(button("Undo").disabled).toBe(true);
    expect(button("Redo").disabled).toBe(true);
    rerender({ allowEdit: true });
    expect(button("Undo").disabled).toBe(false);
    expect(button("Redo").disabled).toBe(false);
  });
});

it("Ctrl+Z does not undo in the idle cell editor", () => {
  const { one } = mount();
  // (false: the browser's own action was prevented)
  expect(
    fireEvent.keyDown(one("#luckysheet-rich-text-editor"), {
      key: "z",
      keyCode: 90,
      ctrlKey: true,
    })
  ).toBe(false);
});

it("the selection hook gets the range with the active cell", () => {
  const afterSelectionChange = jest.fn();
  const { api } = mount([{}], { hooks: { afterSelectionChange } });
  act(() =>
    api().setSelection([
      { row: [0, 0], column: [0, 0] },
      { row: [4, 4], column: [2, 2] },
    ])
  );
  expect(afterSelectionChange).toHaveBeenLastCalledWith(
    "s1",
    expect.objectContaining({ row: [4, 4], column: [2, 2] })
  );
});

it("a host that stores the data on change is not called forever", async () => {
  const data = book([{}]);
  let calls = 0;
  const Host: React.FC = () => {
    const [, setSaved] = useState<any>();
    return (
      <Workbook
        lang="en"
        data={data}
        onChange={(next) => {
          calls += 1;
          if (calls < 200) setSaved({ next });
        }}
      />
    );
  };
  render(<Host />);
  await act(() => new Promise((done) => setTimeout(done, 100)));
  expect(calls).toBeGreaterThan(0);
  expect(calls).toBeLessThan(20);
});

it("a new onChange gets the changes from then on", async () => {
  const first = jest.fn();
  const second = jest.fn();
  const { api, rerender } = mount([{}], { onChange: first });
  rerender({ onChange: second });
  act(() => api().setCellValue(0, 0, "a"));
  await waitFor(() => expect(second).toHaveBeenCalled());
  first.mockClear();
  act(() => api().setCellValue(0, 0, "b"));
  expect(first).not.toHaveBeenCalled();
});

it("a table that may not be pasted adds no rows", () => {
  const { api, one } = mount([{ config: { colReadOnly: { 1: 1 } } }]);
  act(() => api().setSelection([{ row: [9, 9], column: [0, 0] }]));
  const paste = (html: string) => {
    act(() => one("#luckysheet-rich-text-editor").focus());
    selectionCache.isPasteAction = true;
    const event: any = new Event("paste", { bubbles: true, cancelable: true });
    event.clipboardData = {
      files: [],
      items: [],
      getData: (type: string) => (type === "text/html" ? html : ""),
    };
    act(() => {
      document.dispatchEvent(event);
    });
    selectionCache.isPasteAction = false;
    return api().getSheet().data!.length;
  };
  const row = "<tr><td>1</td><td>2</td></tr>";
  expect(paste(`<table>${row}${row}</table>`)).toBe(10);
  const narrow = "<tr><td>1</td></tr>";
  expect(paste(`<table>${narrow}${narrow}</table>`)).toBe(11);
});

describe("reading a sheet not shown yet", () => {
  const mountPending = () => {
    const ref = React.createRef<WorkbookInstance>();
    render(
      <Workbook
        ref={ref}
        lang="en"
        data={book([
          {},
          { celldata: [cell(0, 0, "a"), cell(1, 0, "b")] } as any,
        ])}
      />
    );
    return ref.current!;
  };

  it("a host that saves at once gets its cells", () => {
    const api = mountPending();
    const values = (sheet: any) => sheet.celldata.map((x: any) => x.v.v);
    expect(values(api.getSheet({ id: "s2" }))).toEqual(["a", "b"]);
    expect(values(api.getAllSheets()[1])).toEqual(["a", "b"]);
  });

  it("a range of it gives its cells", () => {
    const range = { row: [0, 1], column: [0, 0] };
    expect(
      mountPending()
        .getCellsByRange(range as any, { id: "s2" })
        .map(([x]: any) => x?.v)
    ).toEqual(["a", "b"]);
  });
});

it("row and column sizes are those of the sheet asked for", () => {
  const { api } = mount([
    { config: { rowlen: { 1: 0 }, columnlen: { 1: 0 } } },
    { defaultRowHeight: 40, defaultColWidth: 120 },
  ]);
  expect(api().getRowHeight([1])).toEqual({ 1: 0 });
  expect(api().getColumnWidth([1])).toEqual({ 1: 0 });
  expect(api().getRowHeight([0], { id: "s2" })).toEqual({ 0: 40 });
  expect(api().getColumnWidth([0], { id: "s2" })).toEqual({ 0: 120 });
  act(() => api().activateSheet({ id: "s2" }));
  expect(api().getRowHeight([0], { id: "s1" })).toEqual({ 0: 19 });
  expect(api().getColumnWidth([0], { id: "s1" })).toEqual({ 0: 73 });
});
