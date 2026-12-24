import { act, fireEvent, render, waitFor } from "@testing-library/react";
import React from "react";
import {
  calculateNow,
  setCalcSettings,
  setNumberSeparators,
} from "@lofcz/tinysheet-core";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";
import { showRibbonItem } from "./ribbonHelpers";

const num = (r: number, c: number, v: number) => ({
  r,
  c,
  v: { v, m: `${v}`, ct: { fa: "General", t: "n" } },
});
const formula = (r: number, c: number, f: string, v: number) => ({
  r,
  c,
  v: { ...num(r, c, v).v, f },
});

function mount(sheets: any[], settings: any = {}) {
  const ref = React.createRef<WorkbookInstance>();
  const view = render(
    <Workbook ref={ref} lang="en" data={sheets} {...settings} />
  );
  const select = (row: number[], column: number[]) =>
    act(() => ref.current!.setSelection([{ row, column }]));
  const whatIf = (label: string) => {
    fireEvent.click(
      showRibbonItem(view.container, "data-tools")!.querySelector("button")!
    );
    fireEvent.click(
      Array.from(
        document.querySelectorAll<HTMLElement>('[role^="menuitem"]')
      ).find((el) => el.textContent!.startsWith(label))!
    );
  };
  const field = (id: string) =>
    document.querySelector<HTMLInputElement>(`#fortune-${id}`)!;
  const pick = (id: string) =>
    fireEvent.click(
      field(id).parentElement!.querySelector<HTMLElement>("[role=button]")!
    );
  const bar = () =>
    view.container.querySelector<HTMLElement>(".fortune-cell-tools-pick");
  const press = (key: string, more = {}) =>
    fireEvent.keyDown(view.container.querySelector(".luckysheet-cell-input")!, {
      key,
      ...more,
    });
  const show = (id: string) => act(() => ref.current!.activateSheet({ id }));
  return { ...view, ref, select, whatIf, field, pick, bar, press, show };
}
const type = (el: HTMLElement, value: string) =>
  fireEvent.change(el, { target: { value } });
const ok = () =>
  fireEvent.click(
    document.querySelector(".ts-dialog-footer .ts-btn--primary")!
  );
const error = () => document.querySelector(".fortune-dt-error")?.textContent;

const model = {
  name: "Sheet1",
  id: "s1",
  order: 0,
  row: 30,
  column: 8,
  celldata: [
    num(0, 1, 2),
    formula(2, 1, "=B1*10", 20),
    num(3, 0, 1),
    num(4, 0, 3),
  ],
  calcChain: [{ r: 2, c: 1, id: "s1" }],
};
const other = {
  name: "My Sheet",
  id: "s2",
  order: 1,
  row: 30,
  column: 8,
  celldata: [num(3, 1, 77), num(4, 1, 78)],
};

describe("references outside the sheet", () => {
  it("are refused by Goal Seek and Data Table", () => {
    const view = mount([model]);
    view.select([2, 2], [1, 1]);
    view.whatIf("Goal Seek");
    type(view.field("goal-seek-to"), "50");
    type(view.field("goal-seek-changing"), "B5000");
    ok();
    expect(error()).toBe(
      "The changing cell must be a single cell with a value, not a formula."
    );
    fireEvent.click(view.getByText("Cancel"));
    view.select([2, 4], [0, 1]);
    view.whatIf("Data Table");
    type(view.field("data-table-col"), "ZZ1");
    ok();
    expect(error()).toBe("Enter a valid row or column input cell.");
  });
});

describe("picking a reference on the sheet", () => {
  it("keeps the command on the sheet it was started on", async () => {
    const view = mount([model, other]);
    view.select([2, 4], [0, 1]);
    view.whatIf("Data Table");
    view.pick("data-table-col");
    await waitFor(() => expect(view.bar()).toBeTruthy());
    view.show("s2");
    view.select([0, 0], [1, 1]);
    fireEvent.click(view.getByText("OK"));
    await waitFor(() =>
      expect(view.field("data-table-col").value).toBe("'My Sheet'!$B$1")
    );
    expect(view.ref.current!.getSheet().id).toBe("s1");
    ok();
    expect(error()).toBe("Enter a valid row or column input cell.");
    type(view.field("data-table-col"), "$B$1");
    ok();
    await waitFor(() =>
      expect(view.ref.current!.getCellValue(4, 1, { id: "s1" })).toBe(30)
    );
    expect(view.ref.current!.getCellValue(3, 1, { id: "s2" })).toBe(77);
    // the table is still selected
    expect(view.ref.current!.getSelection()?.[0]).toMatchObject({
      row: [2, 4],
      column: [0, 1],
    });
  });

  it("Enter takes the reference, Escape drops it, typing does nothing", async () => {
    const view = mount([model]);
    view.select([2, 2], [1, 1]);
    view.whatIf("Goal Seek");
    view.pick("goal-seek-changing");
    await waitFor(() => expect(view.bar()).toBeTruthy());
    view.select([0, 0], [1, 1]);
    view.press("Delete");
    view.press("7");
    expect(view.ref.current!.getCellValue(0, 1)).toBe(2);
    view.press("Enter");
    await waitFor(() =>
      expect(view.field("goal-seek-changing").value).toBe("$B$1")
    );
    expect(view.bar()).toBeNull();

    view.pick("goal-seek-changing");
    await waitFor(() => expect(view.bar()).toBeTruthy());
    view.press("ArrowRight");
    view.press("Escape");
    await waitFor(() =>
      expect(view.field("goal-seek-changing").value).toBe("$B$1")
    );
  });

  it("shows in its own workbook only and ends with it", async () => {
    const first = mount([model]);
    const second = mount([model]);
    first.select([2, 2], [1, 1]);
    first.whatIf("Goal Seek");
    first.pick("goal-seek-changing");
    await waitFor(() => expect(first.bar()).toBeTruthy());
    expect(second.bar()).toBeNull();
    first.unmount();
    second.press("ArrowDown");
    expect(second.bar()).toBeNull();
    second.unmount();
    expect(mount([model]).bar()).toBeNull();
  });
});

describe("Goal Seek", () => {
  afterEach(() => setNumberSeparators());

  it("takes and shows numbers with the decimal comma", async () => {
    setNumberSeparators({ decimal: ",", group: " " });
    const view = mount([model]);
    view.select([2, 2], [1, 1]);
    view.whatIf("Goal Seek");
    type(view.field("goal-seek-to"), "1,5");
    type(view.field("goal-seek-changing"), "B1");
    ok();
    await waitFor(() =>
      expect(view.getByTestId("goal-seek-target").textContent).toBe("1,5")
    );
  });

  it("says that the changing cell is locked", async () => {
    const view = mount([{ ...model, config: { authority: { sheet: 1 } } }]);
    view.select([2, 2], [1, 1]);
    view.whatIf("Goal Seek");
    type(view.field("goal-seek-to"), "50");
    type(view.field("goal-seek-changing"), "B1");
    ok();
    await waitFor(() =>
      expect(
        document.querySelector(".fortune-message-box")?.textContent
      ).toMatch(/protected/)
    );
    expect(document.querySelector(".fortune-goal-seek-status")).toBeNull();
    expect(view.ref.current!.getCellValue(0, 1)).toBe(2);
  });
});

const dataTable = {
  id: "t",
  range: { row: [2, 4], column: [0, 1] },
  colInput: { r: 0, c: 1 },
};
const wait = (ms: number) =>
  act(() => new Promise((resolve) => setTimeout(resolve, ms)));

describe("data tables", () => {
  it("wait for F9 in manual calculation", async () => {
    const view = mount([{ ...model, dataTables: [dataTable] }]);
    await wait(200);
    act(() =>
      view.ref.current!.setContext((ctx) => {
        setCalcSettings(ctx, { mode: "manual" });
      })
    );
    await wait(200);
    const value = () => view.ref.current!.getCellValue(4, 1);
    expect(value()).toBe(30);
    act(() => view.ref.current!.setCellValue(4, 0, 4));
    await wait(200);
    expect(value()).toBe(30);
    act(() => view.ref.current!.setContext((ctx) => calculateNow(ctx)));
    await wait(200);
    expect(value()).toBe(40);
  });

  it("with random numbers settle after a recalculation", async () => {
    let seed = 0;
    const random = jest.spyOn(Math, "random").mockImplementation(() => {
      seed = (seed + 0.137) % 1;
      return seed;
    });
    try {
      const onChange = jest.fn();
      const view = mount(
        [
          {
            ...model,
            celldata: [
              num(0, 1, 2),
              formula(2, 1, "=B1+RAND()", 2),
              num(3, 0, 10),
              num(4, 0, 30),
            ],
            dataTables: [dataTable],
          },
        ],
        { onChange }
      );
      await wait(400);
      const value = () => view.ref.current!.getCellValue(4, 1);
      expect(Math.floor(value())).toBe(30);
      onChange.mockClear();
      const before = value();
      await wait(400);
      expect(onChange).not.toHaveBeenCalled();
      expect(value()).toBe(before);
      act(() => view.ref.current!.setCellValue(3, 0, 20));
      await wait(400);
      expect(Math.floor(view.ref.current!.getCellValue(3, 1))).toBe(20);
      // the edit and the table's values
      expect(onChange.mock.calls.length).toBeLessThan(5);
    } finally {
      random.mockRestore();
    }
  });
});

describe("the Flash Fill notice", () => {
  it("undoes the fill only, not a later edit", async () => {
    const word = (r: number, c: number, v: string) => ({
      r,
      c,
      v: { v, m: v },
    });
    const view = mount([
      {
        name: "Sheet1",
        id: "s1",
        celldata: [
          word(0, 0, "Nancy Davolio"),
          word(0, 1, "Nancy"),
          word(1, 0, "Andrew Fuller"),
        ],
      },
      other,
    ]);
    view.select([1, 1], [1, 1]);
    fireEvent.click(
      showRibbonItem(view.container, "flash-fill")!.querySelector("button")!
    );
    const undo = () =>
      view.container.querySelector<HTMLElement>(
        ".fortune-cell-tools-notice-action"
      );
    await waitFor(() => expect(undo()).toBeTruthy());
    expect(view.ref.current!.getCellValue(1, 1)).toBe("Andrew");
    act(() => view.ref.current!.setCellValue(5, 5, "later"));
    await waitFor(() => expect(undo()).toBeNull());
    expect(
      view.container.querySelector(".fortune-cell-tools-notice")
    ).toBeTruthy();
    view.show("s2");
    await waitFor(() =>
      expect(
        view.container.querySelector(".fortune-cell-tools-notice")
      ).toBeNull()
    );
  });
});
