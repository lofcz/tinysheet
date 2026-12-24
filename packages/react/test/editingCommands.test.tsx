import { act, fireEvent, render, waitFor } from "@testing-library/react";
import { createFilter, saveFilter } from "@lofcz/tinysheet-core";
import React from "react";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";
import { fillSeries } from "../src/components/Ribbon/commands/home/editing";
import { showRibbonItem } from "./ribbonHelpers";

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

const menuItem = (name: RegExp) =>
  Array.from(document.querySelectorAll<HTMLElement>("[role^=menuitem]")).find(
    (el) => name.test(el.textContent!)
  )!;

it("Fill Series leaves the rows a filter hides", () => {
  const view = mount([
    {
      celldata: ["h", 1, "hidden", "x", "y"].map((v, r) =>
        text(
          r,
          0,
          v,
          typeof v === "number" ? { ct: { fa: "General", t: "n" } } : {}
        )
      ),
    },
  ]);
  act(() => view.api().setSelection([{ row: [0, 4], column: [0, 0] }]));
  act(() => view.api().setContext((ctx) => createFilter(ctx)));
  act(() =>
    view.api().setContext((ctx) => {
      saveFilter(ctx, true, { 2: 0 }, { type: "values" } as any, 0, 4, 0, 0, 0);
    })
  );
  act(() => view.api().setSelection([{ row: [1, 4], column: [0, 0] }]));
  act(() =>
    view
      .api()
      .setContext((ctx) =>
        fillSeries(ctx, { byRows: false, growth: false, step: 1, stop: null })
      )
  );
  expect([1, 2, 3, 4].map((r) => view.value(r, 0))).toEqual([
    1,
    "hidden",
    3,
    4,
  ]);
});

it("Clear All clears the validation, Clear Formats leaves it", async () => {
  const rule = {
    type: "number_whole",
    type2: "between",
    value1: "1",
    value2: "9",
  };
  const view = mount([
    {
      celldata: [text(1, 1, 5)],
      dataVerification: { "1_1": rule, "2_2": rule },
    },
  ]);
  const rules = () => Object.keys(view.api().getSheet().dataVerification!);
  const clear = async (name: RegExp) => {
    fireEvent.click(
      showRibbonItem(view.container, "clear-format")!.querySelector("button")!
    );
    await waitFor(() => expect(menuItem(name)).toBeTruthy());
    fireEvent.click(menuItem(name));
  };
  view.select([1, 1]);
  await clear(/^Clear Formats/);
  expect(rules()).toEqual(["1_1", "2_2"]);
  await clear(/^Clear All/);
  expect(rules()).toEqual(["2_2"]);
});

it("rows are inserted at all the selected ranges or at none", async () => {
  const view = mount([
    { celldata: [text(5, 0, "b")], config: { rowReadOnly: { 1: 1 } } },
  ]);
  view.select([1, 0], [5, 0]);
  const insert = async () => {
    fireEvent.click(
      Array.from(
        showRibbonItem(view.container, "cells-insert")!.querySelectorAll(
          "button"
        )
      ).pop()!
    );
    await waitFor(() => expect(menuItem(/Sheet Rows/)).toBeTruthy());
    fireEvent.click(menuItem(/Sheet Rows/));
    await act(() => new Promise((done) => setTimeout(done, 20)));
  };
  await insert();
  expect(view.api().getSheet().data).toHaveLength(30);
  expect(document.querySelector("[role=dialog]")).not.toBeNull();
});

it("notes shown in a read-only workbook are no change of it", async () => {
  const ops: any[] = [];
  const view = mount(
    [{ celldata: [text(1, 1, "x", { ps: { value: "note", isShow: false } })] }],
    { allowEdit: false, onOp: (list: any[]) => ops.push(...list) }
  );
  view.select([1, 1]);
  ops.length = 0;
  const showAll = async () => {
    fireEvent.click(
      showRibbonItem(view.container, "review-notes")!.querySelector("button")!
    );
    await waitFor(() => expect(menuItem(/Show All/)).toBeTruthy());
    fireEvent.click(menuItem(/Show All/));
  };
  await showAll();
  await waitFor(() => expect(view.one("#comment-box-1_1")).not.toBeNull());
  await showAll();
  await waitFor(() => expect(view.one("#comment-box-1_1")).toBeNull());
  expect(ops).toEqual([]);
});
