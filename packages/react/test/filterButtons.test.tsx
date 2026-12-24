import { act, fireEvent, render, waitFor } from "@testing-library/react";
import React from "react";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";
import { headerFilterMenu } from "../src/components/ContextMenu/headerFilter";

const text = (r: number, c: number, v: string) => ({ r, c, v: { v, m: v } });

function mount(extra: any = {}, settings: any = {}) {
  const ref = React.createRef<WorkbookInstance>();
  const { container } = render(
    <Workbook
      ref={ref}
      lang="en"
      data={[
        {
          name: "Sheet1",
          id: "s1",
          row: 60,
          column: 8,
          defaultRowHeight: 19,
          defaultColWidth: 73,
          celldata: [
            text(0, 0, "Name"),
            text(0, 1, "Town"),
            text(0, 2, "Age"),
            text(1, 0, "a"),
            text(1, 1, "b"),
            text(1, 2, "c"),
          ],
          filter_select: { row: [0, 9], column: [0, 2] },
          ...extra,
        },
      ]}
      {...settings}
    />
  );
  const buttons = () =>
    Array.from(
      container.querySelectorAll<HTMLElement>(".luckysheet-filter-options")
    );
  const menuColumn = () => {
    let col: number | undefined;
    act(() =>
      ref.current!.setContext(
        (ctx) => {
          col = ctx.filterContextMenu?.col;
        },
        { noHistory: true }
      )
    );
    return col;
  };
  return { ref, container, buttons, menuColumn };
}

it("a hidden column has no filter button", async () => {
  const view = mount({ config: { colhidden: { 1: 0 } } });
  await waitFor(() => expect(view.buttons()).toHaveLength(2));
  fireEvent.click(view.buttons()[1]);
  expect(view.menuColumn()).toBe(2);
});

it("columns can be without a button, in the AutoFilter and in tables", async () => {
  const view = mount({
    filter_select: { row: [0, 9], column: [0, 2], hiddenButtons: [1] },
    tables: [
      {
        name: "Table1",
        range: { row: [20, 22], column: [0, 2] },
        headerRow: true,
        totalRow: false,
        columns: [
          { name: "A", hiddenButton: true },
          { name: "B" },
          { name: "C" },
        ],
      },
    ],
  });
  await waitFor(() => expect(view.buttons()).toHaveLength(4));
  const names = view.buttons().map((el) => el.getAttribute("aria-label"));
  ["Name", "Age", "B", "C"].forEach((name) =>
    expect(names.some((label) => label?.includes(name))).toBe(true)
  );
  expect(names.some((label) => label?.includes("Town"))).toBe(false);
  // nor does Alt+Down open the menu there
  const menuOf = (r: number, c: number) => {
    let menu;
    act(() =>
      view.ref.current!.setContext(
        (ctx) => {
          ctx.luckysheet_select_save = [
            { row: [r, r], column: [c, c], row_focus: r, column_focus: c },
          ];
          menu = headerFilterMenu(ctx, r, c)?.menu.col;
        },
        { noHistory: true }
      )
    );
    return menu;
  };
  expect([menuOf(0, 0), menuOf(0, 1)]).toEqual([0, undefined]);
  expect([menuOf(20, 0), menuOf(20, 1)]).toEqual([undefined, 1]);
});

it("a hidden header row has none", async () => {
  const view = mount({ config: { rowhidden: { 0: 0 } } });
  await waitFor(() =>
    expect(
      view.container.querySelector("#luckysheet-filter-selected-sheet")
    ).toBeTruthy()
  );
  expect(view.buttons()).toHaveLength(0);
});

it.each([
  ["rangeRow", 0, "300px", "54px"],
  ["rangeColumn", 0, "0px", "254px"],
  ["rangeBoth", 0, "300px", "254px"],
  ["rangeBoth", 1, "300px", "254px"],
])(
  "the buttons stay on a frozen header (%s, %i)",
  async (type, n, top, left) => {
    const view = mount({
      frozen: { type, range: { row_focus: n, column_focus: n } },
    });
    await waitFor(() => expect(view.buttons()).toHaveLength(3));
    const bar = (axis: string) =>
      view.container.querySelector(`.luckysheet-scrollbar-${axis}`)!;
    fireEvent.scroll(bar("y"), { target: { scrollTop: 300 } });
    fireEvent.scroll(bar("x"), { target: { scrollLeft: 200 } });
    await waitFor(() => {
      const { style } = view.buttons()[0];
      expect([style.top, style.left]).toEqual([top, left]);
    });
  }
);

it("Enter opens the menu of a focused button", async () => {
  const view = mount();
  await waitFor(() => expect(view.buttons()).toHaveLength(3));
  const button = view.buttons()[1];
  expect(button.getAttribute("role")).toBe("button");
  expect(button.getAttribute("aria-label")).toContain("Town");
  button.focus();
  fireEvent.keyDown(button, { key: "Enter" });
  expect(view.menuColumn()).toBe(1);
});
