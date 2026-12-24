import { act, fireEvent, render, waitFor } from "@testing-library/react";
import React from "react";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";
import { fillSeries } from "../src/components/Ribbon/commands/home/editing";
import { showRibbonItem, showRibbonTab } from "./ribbonHelpers";

beforeAll(() => {
  Element.prototype.scrollIntoView = () => {};
  document.execCommand = () => true;
});

const num = (r: number, c: number, v: number, more: any = {}) => ({
  r,
  c,
  v: { v, m: `${v}`, ct: { fa: "General", t: "n" }, ...more },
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
  const api = () => ref.current!;
  const select = (row: [number, number], column: [number, number]) =>
    act(() => api().setSelection([{ row, column }]));
  const cell = (r: number, c: number): any => api().getSheet().data![r][c];
  return { container, api, select, cell };
}

const settle = (ms = 20) =>
  act(() => new Promise((done) => setTimeout(done, ms)));

const menuItem = (name: RegExp) =>
  Array.from(document.querySelectorAll<HTMLElement>("[role^=menuitem]")).find(
    (el) => name.test(el.textContent!)
  )!;

async function openMenu(container: HTMLElement, id: string, item: RegExp) {
  fireEvent.click(
    Array.from(showRibbonItem(container, id)!.querySelectorAll("button")).pop()!
  );
  await waitFor(() => expect(menuItem(item)).toBeTruthy());
  return menuItem(item);
}

const choose = async (container: HTMLElement, id: string, item: RegExp) => {
  fireEvent.click(await openMenu(container, id, item));
  await settle();
};

describe("Fill Series", () => {
  const series = { byRows: false, growth: false, step: 1, stop: null };

  it("recalculates the formulas that read the filled cells", async () => {
    const view = mount([
      {
        celldata: [
          num(0, 0, 1),
          num(0, 2, 1, { f: "=SUM(A1:A4)" }),
          num(1, 0, 9, { f: "=3*3" }),
        ],
        calcChain: [
          { r: 0, c: 2, id: "s1" },
          { r: 1, c: 0, id: "s1" },
        ],
      },
    ]);
    view.select([0, 3], [0, 0]);
    act(() => view.api().setContext((ctx) => fillSeries(ctx, series)));
    await settle();
    expect([0, 1, 2, 3].map((r) => view.cell(r, 0).v)).toEqual([1, 2, 3, 4]);
    expect(view.cell(1, 0).f).toBeUndefined();
    expect(view.cell(0, 2).v).toBe(10);
  });

  it("fills cells that held text with an apostrophe", async () => {
    const view = mount([
      {
        celldata: [
          num(0, 0, 1),
          { r: 1, c: 0, v: { v: "x", m: "x", qp: 1, ct: { fa: "@", t: "s" } } },
        ],
      },
    ]);
    view.select([0, 1], [0, 0]);
    act(() => view.api().setContext((ctx) => fillSeries(ctx, series)));
    await settle();
    expect(view.cell(1, 0)).toMatchObject({ v: 2, ct: { t: "n" } });
    expect(view.cell(1, 0).qp).toBeUndefined();
  });

  it("ends where a growth series leaves the numbers", async () => {
    const view = mount([{ celldata: [num(0, 0, 1e200)] }]);
    view.select([0, 3], [0, 0]);
    act(() =>
      view
        .api()
        .setContext((ctx) =>
          fillSeries(ctx, { ...series, growth: true, step: 1e100 })
        )
    );
    await settle();
    expect(view.cell(1, 0).v).toBe(1e300);
    expect(view.cell(2, 0)?.v ?? null).toBeNull();
  });
});

it("Lock Cell is off while the sheet is protected", async () => {
  const view = mount([
    {
      celldata: [num(0, 0, 1, { lo: 0 })],
      config: { authority: { sheet: 1, formatCells: 1 } },
    },
  ]);
  view.select([0, 0], [0, 0]);
  await choose(view.container, "cells-format", /^Lock Cell/);
  expect(view.cell(0, 0).lo).toBe(0);
});

it("the indent of every cell changes by one step", async () => {
  const view = mount([
    {
      celldata: [
        num(0, 0, 1),
        num(1, 0, 2, { ind: 3, ht: "1" }),
        num(2, 0, 3, { ind: 2, ht: "2" }),
      ],
    },
  ]);
  view.select([0, 2], [0, 0]);
  const press = async (id: string) => {
    fireEvent.click(
      showRibbonItem(view.container, id)!.querySelector("button")!
    );
    await settle();
  };
  await press("indent-increase");
  expect([0, 1, 2].map((r) => view.cell(r, 0).ind)).toEqual([1, 4, 3]);
  expect([0, 1, 2].map((r) => `${view.cell(r, 0).ht}`)).toEqual([
    "1",
    "1",
    "2",
  ]);
  await press("indent-decrease");
  expect([0, 1, 2].map((r) => view.cell(r, 0).ind ?? 0)).toEqual([0, 3, 2]);
});

describe("grouped sheets", () => {
  const grouped = () => {
    const view = mount([{}, {}, {}]);
    act(() =>
      view.api().setContext((ctx) => {
        ctx.groupedSheetIds = ["s1", "s2"];
      })
    );
    return view;
  };

  it("are hidden together", async () => {
    const view = grouped();
    await openMenu(view.container, "cells-format", /Hide & Unhide/);
    fireEvent.click(menuItem(/Hide & Unhide/));
    await waitFor(() => expect(menuItem(/^Hide Sheet/)).toBeTruthy());
    fireEvent.click(menuItem(/^Hide Sheet/));
    await settle();
    expect(
      view
        .api()
        .getAllSheets()
        .filter((s) => s.hide === 1)
        .map((s) => s.id)
    ).toEqual(["s1", "s2"]);
  });

  it("are deleted together, in one step", async () => {
    const view = grouped();
    await choose(view.container, "cells-delete", /^Delete Sheet$/);
    expect(
      view
        .api()
        .getAllSheets()
        .map((s) => s.id)
    ).toEqual(["s3"]);
    act(() => view.api().handleUndo());
    expect(
      view
        .api()
        .getAllSheets()
        .map((s) => s.id)
        .sort()
    ).toEqual(["s1", "s2", "s3"]);
  });
});

/** What every ribbon button and menu entry of a workbook changes. */
async function sweep(sheets: any[], props: any = {}) {
  const ops: any[] = [];
  const view = mount(sheets, {
    ...props,
    onOp: (o: any[]) => ops.push(...o),
  });
  await settle(60);
  view.select([0, 2], [0, 0]);
  const changed: string[] = [];
  const buttons = (id: string) =>
    Array.from(
      view.container.querySelectorAll<HTMLButtonElement>(
        `.fortune-ribbon-commands [data-item="${id}"] button`
      )
    );
  const entries = () =>
    Array.from(document.querySelectorAll<HTMLElement>("[role^=menuitem]"));
  const press = async (el: HTMLElement, what: string) => {
    ops.length = 0;
    fireEvent.click(el);
    await settle(5);
    if (ops.length) changed.push(`${what}: ${JSON.stringify(ops[0].path)}`);
  };
  const closeAll = async () => {
    document
      .querySelectorAll<HTMLElement>(".fortune-modal-container")
      .forEach((m) => fireEvent.keyDown(m, { key: "Escape" }));
    fireEvent.keyDown(document.activeElement ?? document.body, {
      key: "Escape",
    });
    fireEvent.mouseDown(document.body);
    await settle(5);
  };
  const tabs = Array.from(
    view.container.querySelectorAll<HTMLElement>(".fortune-ribbon [role=tab]")
  ).map((t) => t.dataset.tab!);
  for (const tab of tabs) {
    showRibbonTab(view.container, tab);
    const ids = Array.from(
      view.container.querySelectorAll<HTMLElement>(
        ".fortune-ribbon-commands [data-item]"
      )
    ).map((el) => el.dataset.item!);
    for (const id of ids) {
      for (let i = 0; i < buttons(id).length; i += 1) {
        if (!buttons(id)[i].disabled) {
          await press(buttons(id)[i], `${id}#${i}`);
          const labels = entries().map((el) => el.textContent!);
          await closeAll();
          for (let k = 0; k < labels.length && buttons(id)[i]; k += 1) {
            fireEvent.click(buttons(id)[i]);
            await settle(5);
            const el = entries()[k];
            if (el && el.getAttribute("aria-disabled") !== "true") {
              await press(el, `${id} › ${labels[k]}`);
            }
            await closeAll();
          }
        }
      }
    }
  }
  return changed;
}

const filled = {
  celldata: [num(0, 0, 1), num(1, 0, 2, { f: "=A1+1" }), num(2, 0, 3)],
  calcChain: [{ r: 1, c: 0, id: "s1" }],
};

it("a read-only workbook is not changed by any ribbon button", async () => {
  expect(await sweep([filled, {}], { allowEdit: false })).toEqual([]);
}, 120000);

it("a refused Clear Contents is no step to undo", async () => {
  const ops: any[] = [];
  const view = mount([{ ...filled, config: { authority: { sheet: 1 } } }], {
    onOp: (o: any[]) => ops.push(...o),
  });
  await settle(60);
  view.select([0, 2], [0, 0]);
  ops.length = 0;
  await choose(view.container, "clear-format", /^Clear Contents/);
  expect(view.cell(0, 0).v).toBe(1);
  expect(ops).toEqual([]);
});
