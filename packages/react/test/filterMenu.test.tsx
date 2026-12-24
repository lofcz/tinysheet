import { act, fireEvent, render } from "@testing-library/react";
import React, { useMemo, useState } from "react";
import produce from "immer";
import { Context, defaultContext } from "@lofcz/tinysheet-core";
import WorkbookContext from "../src/context";
import FilterMenu from "../src/components/ContextMenu/FilterMenu";

const rect = (left: number, top: number, width: number, height: number) =>
  ({
    left,
    top,
    width,
    height,
    right: left + width,
    bottom: top + height,
  }) as DOMRect;

const cell = (v: string | number, more = {}) => ({
  v,
  m: `${v}`,
  ct: { fa: "General", t: typeof v === "number" ? "n" : "g" },
  ...more,
});
const day = (v: number) => ({ v, m: `${v}`, ct: { fa: "yyyy-mm-dd", t: "d" } });

function makeContext(values: any[], filter: any = {}): Context {
  const last = values.length;
  const rowhidden = Object.assign(
    {},
    ...Object.values<any>(filter).map((f) => f.rowhidden)
  );
  const range = { row: [0, last], column: [0, 1] };
  return {
    ...defaultContext({} as any),
    lang: "en",
    currentSheetId: "s1",
    allowEdit: true,
    luckysheetfile: [
      {
        name: "Sheet1",
        id: "s1",
        order: 0,
        data: [cell("Head"), ...values].map((v) => [v, null]),
        config: { rowhidden },
      },
    ],
    config: { rowhidden },
    filter,
    luckysheet_filter_save: range,
    filterContextMenu: {
      x: 20,
      y: 30,
      col: 0,
      startRow: 0,
      endRow: last,
      startCol: 0,
      endCol: 1,
      hiddenRows: Object.keys(filter[0]?.rowhidden ?? {}).map(Number),
      listBoxMaxHeight: 400,
    },
  } as unknown as Context;
}

const settings = {
  filterContextMenu: [
    "sort-by-asc",
    "sort-by-desc",
    "|",
    "filter-by-color",
    "filter-by-condition",
    "filter-by-value",
  ],
} as any;

let current: Context;

const Harness: React.FC<{ initial: Context }> = ({ initial }) => {
  const [context, setState] = useState(initial);
  current = context;
  const [refs] = useState(() => ({
    workbookContainer: { current: document.createElement("div") },
    cellInput: { current: null as HTMLInputElement | null },
  }));
  refs.workbookContainer.current.getBoundingClientRect = () =>
    rect(100, 200, 800, 500);
  const value = useMemo(
    () => ({
      context,
      setContext: ((recipe: (ctx: Context) => void) => {
        setState((prev) => produce(prev, recipe));
      }) as any,
      refs: refs as any,
      settings,
    }),
    [context, refs]
  );
  return (
    <WorkbookContext.Provider value={value}>
      <input data-testid="cell" ref={refs.cellInput} />
      <FilterMenu />
    </WorkbookContext.Provider>
  );
};

const open = (values: any[], filter?: any) =>
  render(<Harness initial={makeContext(values, filter)} />);
const hidden = () => Object.keys(current.config.rowhidden ?? {}).map(Number);
const searchBox = (view: ReturnType<typeof open>) =>
  view.container.querySelector(".filtermenu-input-container input")!;
const search = (view: ReturnType<typeof open>, value: string) =>
  fireEvent.change(searchBox(view), {
    target: { value },
  });
const ok = (view: ReturnType<typeof open>) =>
  view.getByRole("button", { name: "Confirm" }) as HTMLButtonElement;

test("sorting closes the menu, whose rows no longer fit", () => {
  const view = open([cell("b"), cell("a")]);
  expect(document.activeElement).toBe(view.getAllByRole("menuitem")[0]);
  fireEvent.click(view.getAllByRole("menuitem")[0]);
  expect(current.filterContextMenu).toBeUndefined();
  expect(current.luckysheetfile[0].data![1][0]!.v).toBe("a");
  expect(document.activeElement).toBe(view.getByTestId("cell"));
});

test("OK and Enter filter by the values the search has found", () => {
  const values = [cell("apple"), cell("pear"), cell("Pineapple"), cell("fig")];
  let view = open(values);
  search(view, "apple");
  fireEvent.click(ok(view));
  expect(hidden()).toEqual([2, 4]);
  expect(current.filterContextMenu).toBeUndefined();
  view.unmount();

  view = open(values);
  search(view, "apple");
  fireEvent.click(view.getByRole("checkbox", { name: "Pineapple" }));
  fireEvent.keyDown(searchBox(view), {
    key: "Enter",
  });
  expect(hidden()).toEqual([2, 3, 4]);
  view.unmount();

  // an emptied search returns to the filter the menu was opened with
  view = open(values, { 0: { cindex: 0, rowhidden: { 1: 0 } } });
  search(view, "fig");
  search(view, "");
  fireEvent.click(ok(view));
  expect(hidden()).toEqual([1]);
});

test("a search that finds nothing can not be confirmed", () => {
  const view = open([cell("apple"), cell("pear")]);
  search(view, "x");
  expect(ok(view).disabled).toBe(true);
  search(view, "p");
  expect(ok(view).disabled).toBe(false);
});

test("a year stands for the days found in it", () => {
  // 1 and 2 January, 1 February 2024
  const view = open([day(45292), day(45293), day(45323)]);
  search(view, "january");
  const year = view.getByRole("checkbox", { name: "2024" });
  expect((year as HTMLInputElement).checked).toBe(true);
  fireEvent.click(year);
  fireEvent.click(year);
  fireEvent.click(ok(view));
  expect(hidden()).toEqual([3]);
});

test("colours keep the rows another filter hides", () => {
  const red = { bg: "#ff0000" };
  const view = open([cell("a", red), cell("b", red), cell("c")], {
    1: { cindex: 1, rowhidden: { 1: 0 } },
  });
  const item = view.getByText("Filter by color").closest('[role="menuitem"]')!;
  fireEvent.click(item);
  const boxes = view.getAllByRole("checkbox", { name: /^#/ });
  expect(boxes.map((box) => (box as HTMLInputElement).checked)).toEqual([
    true,
    true,
  ]);
  fireEvent.click(view.getByRole("checkbox", { name: "#ffffff" }));
  fireEvent.click(view.getAllByRole("button", { name: "Confirm" })[1]);
  expect(hidden()).toEqual([1, 3]);
});

test("a submenu lies beside its item and within the window", () => {
  const view = open([cell("a"), cell("b")]);
  const item = view.getByText("Text Filters").closest('[role="menuitem"]')!;
  const wrapper = item.parentElement!;
  const spy = jest
    .spyOn(HTMLElement.prototype, "getBoundingClientRect")
    .mockImplementation(function bounds(this: HTMLElement) {
      if (this === wrapper) return rect(150, 300, 200, 30);
      return rect(0, 0, 180, 240);
    });
  try {
    fireEvent.mouseEnter(wrapper);
    let menu = view.container.querySelector<HTMLElement>(
      ".fortune-filter-condition-submenu"
    )!;
    // 350 | 295 in the window, whose workbook starts at 100 | 200
    expect([menu.style.left, menu.style.top]).toEqual(["250px", "95px"]);
    fireEvent.mouseEnter(
      view.getByText("Filter by color").closest('[role="menuitem"]')!
        .parentElement!
    );
    wrapper.getBoundingClientRect = () => rect(900, 700, 100, 30);
    fireEvent.mouseEnter(wrapper);
    menu = view.container.querySelector<HTMLElement>(
      ".fortune-filter-condition-submenu"
    )!;
    // window 1024 x 768: on the left side, moved up
    expect([menu.style.left, menu.style.top]).toEqual(["620px", "328px"]);
  } finally {
    spy.mockRestore();
  }
});

test("the menu works from the keyboard", () => {
  jest.useFakeTimers();
  try {
    const view = open([cell("a"), cell("b")]);
    const [asc, desc, color, condition] = view.getAllByRole("menuitem");
    fireEvent.keyDown(asc, { key: "ArrowDown" });
    expect(document.activeElement).toBe(desc);
    fireEvent.keyDown(desc, { key: "ArrowDown" });
    fireEvent.keyDown(color, { key: "ArrowDown" });
    expect(document.activeElement).toBe(condition);
    fireEvent.keyDown(condition, { key: "Enter" });
    act(() => {
      jest.runAllTimers();
    });
    const submenu = view.container.querySelector(
      ".fortune-filter-condition-submenu"
    )!;
    expect(submenu.contains(document.activeElement)).toBe(true);
    fireEvent.keyDown(document.activeElement!, { key: "ArrowLeft" });
    expect(document.activeElement).toBe(condition);
    fireEvent.keyDown(document.activeElement!, { key: "Escape" });
    expect(current.filterContextMenu).toBeUndefined();
    expect(document.activeElement).toBe(view.getByTestId("cell"));
  } finally {
    jest.useRealTimers();
  }
});

it("filters by the icons of a conditional format", () => {
  const context = makeContext([1, 2, 3].map((v) => cell(v)));
  (context.luckysheetfile[0] as any).luckysheet_conditionformat_save = [
    {
      type: "icons",
      cellrange: [{ row: [1, 2], column: [0, 0] }],
      iconSet: {
        name: "3Arrows",
        thresholds: [
          { type: "num", value: 1.5 },
          { type: "num", value: 9 },
        ],
      },
    },
  ];
  const view = render(<Harness initial={context} />);
  fireEvent.click(view.getByText("Filter by color"));
  expect(view.getByText("Filter by cell icon")).toBeTruthy();
  const names = ["3Arrows 2", "3Arrows 1", "No cell icon"];
  names.forEach((name) =>
    expect((view.getByLabelText(name) as HTMLInputElement).checked).toBe(true)
  );
  fireEvent.click(view.getByLabelText("3Arrows 1"));
  fireEvent.click(view.getByLabelText("No cell icon"));
  const submenu = view.container.querySelector(
    ".luckysheet-filter-bycolor-submenu"
  )!;
  fireEvent.click(submenu.querySelector(".button-primary")!);
  expect(hidden()).toEqual([1, 3]);
  expect(current.filter[0].caljs).toEqual({
    type: "icon",
    icons: [{ set: "3Arrows", index: 1 }],
  });
});
