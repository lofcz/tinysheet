import { act, fireEvent, render, waitFor } from "@testing-library/react";
import React from "react";
import { Workbook, WorkbookInstance } from "../src";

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

const list = (value1: string, more = {}) => ({
  type: "dropdown",
  value1,
  value2: "",
  prohibitInput: false,
  ...more,
});

function mount(rules: any, celldata: any[] = [], props = {}, sheet = {}) {
  const ref = React.createRef<WorkbookInstance>();
  const { container } = render(
    <Workbook
      ref={ref}
      lang="en"
      data={[
        {
          name: "Sheet1",
          id: "s1",
          order: 0,
          status: 1,
          row: 6,
          column: 4,
          celldata,
          dataVerification: rules,
          ...sheet,
        },
      ]}
      {...props}
    />
  );
  const input = container.querySelector<HTMLElement>(".luckysheet-cell-input")!;
  const items = () =>
    Array.from(container.querySelectorAll<HTMLElement>(".dropdown-List-item"));
  const api = () => ref.current!;
  return {
    api,
    items,
    texts: () => items().map((item) => item.textContent),
    marked: () => container.querySelector(".dropdown-List-item.active"),
    select: (r: number, c: number, r2 = r) =>
      act(() => api().setSelection([{ row: [r, r2], column: [c, c] }])),
    open: () =>
      act(() =>
        api().setContext((ctx) => {
          ctx.dataVerificationDropDownList = true;
        })
      ),
    type: (text: string) => {
      input.focus();
      fireEvent.keyDown(input, { key: text[0], keyCode: 65 });
      input.textContent = text;
      fireEvent.input(input);
    },
    press: (key: string, init = {}, target: HTMLElement = input) =>
      fireEvent.keyDown(target, { key, ...init }),
    selected: () => {
      const { row, column } = api().getSelection()![0];
      return [row[0], column[0]];
    },
  };
}

describe("the list of a cell", () => {
  it("enters what was typed, not an entry that contains it", async () => {
    const view = mount({ "0_0": list("10,1,12"), "1_0": list("120,2x") });
    view.select(0, 0);
    view.type("1");
    await waitFor(() => expect(view.marked()?.textContent).toBe("1"));
    view.press("Enter");
    expect(view.api().getCellValue(0, 0)).toBe(1);
    expect(view.selected()).toEqual([1, 0]);

    view.type("2");
    await waitFor(() => expect(view.texts()).toEqual(["120", "2x"]));
    expect(view.marked()).toBeNull();
    view.press("Enter");
    expect(view.api().getCellValue(1, 0)).toBe(2);
  });

  it("completes the entry when nothing else is accepted", async () => {
    const view = mount({ "0_0": list("pear,apple", { prohibitInput: true }) });
    view.select(0, 0);
    view.type("app");
    await waitFor(() => expect(view.marked()?.textContent).toBe("apple"));
    view.press("Tab");
    expect(view.api().getCellValue(0, 0)).toBe("apple");
    expect(view.selected()).toEqual([0, 1]);
  });

  it("stays in the sheet after a pick in its last row or first column", () => {
    const view = mount({ "5_0": list("a,b") });
    view.select(5, 0);
    view.open();
    view.press("Enter");
    expect(view.api().getCellValue(5, 0)).toBe("a");
    expect(view.selected()).toEqual([5, 0]);
    view.open();
    view.press("ArrowDown");
    view.press("Tab", { shiftKey: true });
    expect(view.api().getCellValue(5, 0)).toBe("b");
    expect(view.selected()).toEqual([5, 0]);
  });

  it("an entry takes the place of a formula", () => {
    const view = mount(
      { "0_0": list("5,6") },
      [
        { r: 0, c: 0, v: { v: 3, m: "3", f: "=1+2" } },
        { r: 0, c: 1, v: { v: 6, m: "6", f: "=A1*2" } },
      ],
      {},
      {
        calcChain: [
          { r: 0, c: 0, id: "s1" },
          { r: 0, c: 1, id: "s1" },
        ],
      }
    );
    view.select(0, 0);
    view.open();
    fireEvent.click(view.items()[0]);
    expect(view.api().getCellsByRange({ row: [0, 0], column: [0, 0] })).toEqual(
      [[expect.not.objectContaining({ f: expect.anything() })]]
    );
    expect(view.api().getCellValue(0, 0)).toBe(5);
    expect(view.api().getCellValue(0, 1)).toBe(10);
    act(() => view.api().handleUndo());
    expect(view.api().getCellValue(0, 0, { type: "f" })).toBe("=1+2");
    expect(view.api().getCellValue(0, 1)).toBe(6);
  });

  it("goes away with its rule", () => {
    const view = mount({ "0_0": list("a,b") });
    view.select(0, 0);
    view.open();
    expect(view.texts()).toEqual(["a", "b"]);
    act(() =>
      view.api().setContext((ctx) => {
        ctx.luckysheetfile[0].dataVerification = {};
      })
    );
    expect(view.items()).toEqual([]);
    view.press("Enter");
    expect(view.api().getCellValue(0, 0) ?? null).toBeNull();
  });

  it("writes nothing in a read-only workbook or a locked cell", async () => {
    const views = [
      mount({ "0_0": list("a,b") }, [], { allowEdit: false }),
      mount(
        { "0_0": list("a,b") },
        [],
        {},
        {
          config: { authority: { sheet: 1, selectLockedCells: 1 } },
        }
      ),
    ];
    for (const view of views) {
      view.select(0, 0);
      view.open();
      await waitFor(() => expect(view.items()[0]).toBeDefined());
      fireEvent.click(view.items()[0]);
      expect(view.api().getCellValue(0, 0) ?? null).toBeNull();
    }
  });

  it("leaves the keys of other fields alone and closes with Esc", async () => {
    const view = mount({ "0_0": list("a,b") });
    view.select(0, 0);
    view.open();
    await waitFor(() => expect(view.items().length).toBe(2));
    const field = document.createElement("input");
    document.body.appendChild(field);
    view.press("Enter", {}, field);
    field.remove();
    expect(view.api().getCellValue(0, 0) ?? null).toBeNull();
    view.press("Escape");
    expect(view.items()).toEqual([]);
  });

  it("ticks the entries of the cell it is at", () => {
    const several = list("a,b,c", { type2: "true" });
    const view = mount({ "0_0": several, "1_0": several }, [
      { r: 0, c: 0, v: { v: "a,b", m: "a,b" } },
    ]);
    view.select(0, 0);
    view.open();
    view.select(1, 0);
    view.open();
    fireEvent.click(view.items()[2]);
    expect(view.api().getCellValue(1, 0)).toBe("c");
    fireEvent.click(view.items()[0]);
    expect(view.api().getCellValue(1, 0)).toBe("a,c");
    fireEvent.click(view.items()[2]);
    expect(view.api().getCellValue(1, 0)).toBe("a");
    expect(view.api().getCellValue(0, 0)).toBe("a,b");
  });

  it("renders a window of the entries of a long column", () => {
    const celldata = Array.from({ length: 2000 }, (__, r) => ({
      r,
      c: 1,
      v: { v: `n${r}`, m: `n${r}` },
    }));
    const view = mount({ "0_0": list("=$B$1:$B$2000") }, celldata);
    view.select(0, 0);
    view.open();
    expect(view.items().length).toBeLessThan(100);
    view.press("ArrowUp");
    view.press("Enter");
    expect(view.api().getCellValue(0, 0)).toBe("n1999");
  });
});
