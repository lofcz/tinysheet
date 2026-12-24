import { act, fireEvent, render } from "@testing-library/react";
import React from "react";
import {
  api as coreApi,
  handleTextBackground,
  hideSelected,
  mergeCells,
  moveCellRange,
  pasteClipboardContent,
  sortSelection,
  updateCell,
  updateFormat,
} from "@lofcz/tinysheet-core";
import type { Cell, Context } from "@lofcz/tinysheet-core";
import { Workbook, WorkbookInstance } from "../src";
import { runInsertDelete } from "../src/components/ContextMenu/dialogs";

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

const num = (r: number, c: number, v: any, more: any = {}) => ({
  r,
  c,
  v: {
    v,
    m: String(v),
    ct: { fa: "General", t: typeof v === "number" ? "n" : "g" },
    ...more,
  },
});

const ACTIVE = [
  num(0, 0, 1),
  num(1, 0, 2),
  num(2, 0, 2, { f: "=A1*2" }),
  num(3, 0, "x"),
];
const OTHER = [
  num(0, 0, 5, { bg: "#ff0000", it: 1 }),
  num(1, 0, 45000, { m: "2023-03-15", ct: { fa: "yyyy-mm-dd", t: "d" } }),
  num(2, 0, "keep"),
  num(3, 0, 10, { f: "=A1*2" }),
];

function mount(config: any = {}) {
  const ref = React.createRef<WorkbookInstance>();
  const sheet = (i: number, celldata: any[], more: any = {}) => ({
    name: `Sheet${i}`,
    id: `s${i}`,
    order: i - 1,
    status: i === 1 ? 1 : 0,
    row: 8,
    column: 4,
    celldata,
    calcChain: celldata.flatMap(({ r, c, v }) =>
      v.f ? [{ r, c, id: `s${i}` }] : []
    ),
    ...more,
  });
  const { container } = render(
    <Workbook
      ref={ref}
      lang="en"
      data={[sheet(1, ACTIVE), sheet(2, OTHER, { config }), sheet(3, OTHER)]}
    />
  );
  const api = () => ref.current!;
  // every sheet is there, as after a moment in the browser
  ["s2", "s3", "s1"].forEach((id) => act(() => api().activateSheet({ id })));
  act(() =>
    api().setContext(
      (ctx) => {
        ctx.groupedSheetIds = ["s1", "s2"];
      },
      { noHistory: true }
    )
  );
  const input = container.querySelector<HTMLElement>(".luckysheet-cell-input")!;
  const data = (id: string) => api().getSheet({ id }).data!;
  return {
    api,
    data,
    cell: (id: string, r: number, c = 0) => data(id)[r][c] as Cell | null,
    config: (id: string) => api().getSheet({ id }).config,
    select: (row: number[], column = [0, 0]) =>
      act(() => api().setSelection([{ row, column }])),
    press: (key: string, init: any = {}) =>
      fireEvent.keyDown(input, { key, ...init }),
    type: (text: string) => {
      input.focus();
      fireEvent.keyDown(input, { key: "a", keyCode: 65 });
      input.textContent = text;
      fireEvent.input(input);
      fireEvent.keyDown(input, { key: "Enter", keyCode: 13 });
    },
    run: (recipe: (ctx: Context) => void) =>
      act(() => api().setContext(recipe)),
  };
}
type Book = ReturnType<typeof mount>;

/** Runs an edit and checks that one undo takes it back on every sheet. */
function step(book: Book, edit: () => void) {
  const state = () =>
    JSON.stringify(
      ["s1", "s2", "s3"].map((id) => [book.data(id), book.config(id)])
    );
  const before = JSON.parse(state());
  edit();
  const after = JSON.parse(state());
  expect(after).not.toEqual(before);
  act(() => book.api().handleUndo());
  expect(JSON.parse(state())).toEqual(before);
  act(() => book.api().handleRedo());
  expect(JSON.parse(state())).toEqual(after);
  // not in the group
  expect(after[2]).toEqual(before[2]);
}

describe("grouped sheets", () => {
  it("Ctrl+B leaves the contents and other formats of each sheet", () => {
    const book = mount();
    const before = [0, 1, 2, 3].map((r) => book.cell("s2", r));
    book.select([0, 3], [0, 1]);
    step(book, () => book.press("b", { keyCode: 66, ctrlKey: true }));
    [0, 1, 2, 3].forEach((r) => {
      expect(book.cell("s2", r)).toEqual({ ...before[r], bl: 1 });
      expect(book.cell("s2", r, 1)).toEqual({ bl: 1 });
    });
    book.press("b", { keyCode: 66, ctrlKey: true });
    expect(book.cell("s2", 0)?.bl).toBeFalsy();
    expect(book.cell("s2", 0)).toMatchObject({ v: 5, it: 1, bg: "#ff0000" });
  });

  it("a fill colour only changes the fill", () => {
    const book = mount();
    book.select([0, 3]);
    step(book, () =>
      book.run((ctx) => handleTextBackground(ctx, null as any, "#00ff00"))
    );
    expect(book.cell("s2", 0)).toMatchObject({ v: 5, it: 1, bg: "#00ff00" });
    expect(book.cell("s2", 1)).toMatchObject({ v: 45000, m: "2023-03-15" });
    expect(book.cell("s2", 3)).toMatchObject({ f: "=A1*2", bg: "#00ff00" });
  });

  it("a number format shows each sheet's own values", () => {
    const book = mount();
    book.select([0, 3]);
    step(book, () =>
      book.run((ctx) => {
        const data = ctx.luckysheetfile[0].data!;
        updateFormat(ctx, null as any, data, "ct", "0.00");
      })
    );
    expect(book.cell("s2", 0)).toMatchObject({ v: 5, m: "5.00", it: 1 });
    expect(book.cell("s2", 1)).toMatchObject({
      v: 45000,
      m: "45000.00",
      ct: { fa: "0.00", t: "n" },
    });
    expect(book.cell("s2", 2)).toMatchObject({ v: "keep", m: "keep" });
    expect(book.cell("s2", 3)).toMatchObject({ f: "=A1*2", m: "10.00" });
  });

  it("a typed value keeps the formats and is no edit of its dependents", () => {
    const book = mount();
    book.select([0, 0]);
    step(book, () => book.type("9"));
    expect(book.cell("s1", 2)).toMatchObject({ f: "=A1*2", v: 18 });
    expect(book.cell("s2", 0)).toMatchObject({ v: 9, it: 1, bg: "#ff0000" });
    expect(book.cell("s2", 2)).toMatchObject({ v: "keep" });
    expect(book.cell("s2", 3)).toMatchObject({ f: "=A1*2", v: 18 });
    // over a date, in the format of the cell there
    book.select([1, 1]);
    book.type("45001");
    expect(book.cell("s2", 1)).toMatchObject({
      v: 45001,
      m: "2023-03-16",
      ct: { fa: "yyyy-mm-dd", t: "d" },
    });
    // and over a formula
    book.select([3, 3]);
    book.type("7");
    expect(book.cell("s2", 3)).toMatchObject({ v: 7 });
    expect(book.cell("s2", 3)?.f).toBeUndefined();
    book.select([0, 0]);
    book.type("1");
    expect(book.cell("s2", 3)).toMatchObject({ v: 7 });
  });

  it("a formula calculates with the cells of each sheet", () => {
    const book = mount();
    book.select([0, 0], [1, 1]);
    step(book, () => book.type("=A1+1"));
    expect(book.cell("s1", 0, 1)).toMatchObject({ f: "=A1+1", v: 2 });
    expect(book.cell("s2", 0, 1)).toMatchObject({ f: "=A1+1", v: 6 });
  });

  it("the results of a spill are no entries", () => {
    const book = mount();
    act(() => book.api().setCellValue(5, 1, "own", { id: "s2" }));
    book.select([4, 4], [1, 1]);
    book.type("=A1:A3*1");
    expect(book.cell("s1", 5, 1)?.v).toBe(2);
    expect(book.cell("s2", 5, 1)?.v).toBe("own");
    expect(book.cell("s2", 4, 1)?.f).toBe("=A1:A3*1");
  });

  it("Delete keeps the formats", () => {
    const book = mount();
    book.select([0, 0]);
    step(book, () => book.press("Delete", { keyCode: 46 }));
    expect(book.cell("s2", 0)).toMatchObject({ it: 1, bg: "#ff0000" });
    expect(book.cell("s2", 0)?.v).toBeUndefined();
    expect(book.cell("s2", 3)?.v).toBe(0);
  });

  it("pasted values are entered on every sheet", () => {
    const book = mount();
    book.select([0, 0]);
    step(book, () =>
      book.run((ctx) => pasteClipboardContent(ctx, "", "11\t12\n13\t14"))
    );
    [
      [0, 0, 11],
      [0, 1, 12],
      [1, 0, 13],
      [1, 1, 14],
    ].forEach(([r, c, v]) => {
      expect(book.cell("s1", r, c)?.v).toBe(v);
      expect(book.cell("s2", r, c)?.v).toBe(v);
    });
    expect(book.cell("s2", 2)).toMatchObject({ v: "keep" });
  });

  it("row and column commands repeat what they changed", () => {
    const book = mount({ rowlen: { 5: 44 }, columnlen: { 3: 99 } });
    step(book, () =>
      book.run((ctx) => {
        coreApi.setRowHeight(ctx, { 1: 50 }, {}, true);
        coreApi.setColumnWidth(ctx, { 2: 120 }, {}, true);
      })
    );
    expect(book.config("s2")).toMatchObject({
      rowlen: { 1: 50, 5: 44 },
      columnlen: { 2: 120, 3: 99 },
    });
    book.select([2, 2]);
    step(book, () => book.run((ctx) => void hideSelected(ctx, "row")));
    expect(book.config("s2")?.rowhidden).toEqual({ 2: 0 });
    expect(book.cell("s2", 0)).toMatchObject({ v: 5 });
  });

  it("rows and columns are inserted and deleted on every sheet", () => {
    const book = mount();
    const whole = (row: number[], column: number[], type: "row" | "column") =>
      book.run((ctx) => {
        ctx.luckysheet_select_save = [
          {
            ...ctx.luckysheet_select_save![0],
            row,
            column,
            row_select: type === "row",
            column_select: type === "column",
          },
        ];
      });
    const rows = (id: string) =>
      book
        .data(id)
        .flatMap((row, r) =>
          row[0]?.v != null ? [[r, row[0].f ?? row[0].v]] : []
        );
    act(() => book.api().setCellValue(6, 3, "=Sheet2!A4", { id: "s1" }));
    whole([1, 2], [0, 3], "row");
    step(book, () => book.press("+", { ctrlKey: true, code: "NumpadAdd" }));
    expect(book.data("s1").length).toBe(10);
    expect(book.data("s2").length).toBe(10);
    expect(rows("s2")).toEqual([
      [0, 5],
      [3, 45000],
      [4, "keep"],
      [5, "=A1*2"],
    ]);
    expect(book.cell("s1", 8, 3)?.f).toBe("=Sheet2!A6");
    whole([0, 0], [0, 3], "row");
    step(book, () => book.press("-", { ctrlKey: true }));
    expect(rows("s2")).toEqual([
      [2, 45000],
      [3, "keep"],
      [4, "=#REF!*2"],
    ]);
    whole([0, 8], [0, 0], "column");
    step(book, () => book.press("-", { ctrlKey: true }));
    expect(book.data("s1")[0].length).toBe(3);
    expect(book.data("s2")[0].length).toBe(3);
    expect(book.data("s3")[0].length).toBe(4);
  });

  it("the deleted rows' place stays selected", () => {
    const book = mount();
    const select = (row: number[]) =>
      book.run((ctx) => {
        ctx.luckysheet_select_save = [
          {
            ...ctx.luckysheet_select_save![0],
            row,
            column: [0, 3],
            row_select: true,
          },
        ];
      });
    const selected = () => book.api().getSelection()![0].row;
    select([1, 2]);
    book.press("-", { ctrlKey: true });
    expect(selected()).toEqual([1, 2]);
    book.press("ArrowDown", { keyCode: 40 });
    expect(selected()).toEqual([2, 2]);
    select([5, 5]);
    book.press("-", { ctrlKey: true });
    expect(book.data("s1").length).toBe(5);
    expect(selected()).toEqual([4, 4]);
  });

  it("calls of the host and changes of other editors keep to their sheet", () => {
    const book = mount();
    const before = JSON.stringify(book.data("s2"));
    act(() => book.api().setCellValue(0, 0, 77, { id: "s1" }));
    act(() => book.api().setCellFormat(1, 0, "bl", 1, { id: "s1" }));
    act(() =>
      book.api().applyOp([
        {
          op: "replace",
          id: "s1",
          path: ["data", 2, 0],
          value: { v: "theirs", m: "theirs" },
        },
      ])
    );
    expect(book.cell("s1", 0)?.v).toBe(77);
    expect(book.cell("s1", 2)?.v).toBe("theirs");
    expect(JSON.stringify(book.data("s2"))).toBe(before);
  });

  it("rows stay on a protected sheet of the group, with its filter too", () => {
    const book = mount({
      authority: { sheet: 1, selectLockedCells: 1, selectunLockedCells: 1 },
    });
    book.run((ctx) => {
      ctx.luckysheet_select_save = [
        {
          ...ctx.luckysheet_select_save![0],
          row: [0, 0],
          column: [0, 3],
          row_select: true,
        },
      ];
    });
    book.press("-", { ctrlKey: true });
    expect(book.data("s1").length).toBe(7);
    expect(book.data("s2").length).toBe(8);
    expect(book.cell("s2", 0)?.v).toBe(5);
  });

  it("an entry equal to the active cell is entered on the other sheets", () => {
    const book = mount();
    book.select([0, 0]);
    step(book, () => book.type("1"));
    expect(book.cell("s2", 0)).toMatchObject({ v: 1, it: 1, bg: "#ff0000" });
    book.select([2, 2]);
    book.type("=A1*2");
    expect(book.cell("s2", 2)).toMatchObject({ f: "=A1*2", v: 2 });
    book.select([1, 1]);
    book.run((ctx) => pasteClipboardContent(ctx, "", "2\n"));
    expect(book.cell("s2", 1)?.v).toBe(2);
    // nothing typed into an empty cell enters nothing
    act(() => book.api().setCellValue(6, 0, "own", { id: "s2" }));
    book.select([6, 6]);
    book.press("F2", { keyCode: 113 });
    book.press("Enter", { keyCode: 13 });
    expect(book.cell("s2", 6)?.v).toBe("own");
  });

  it("a shorter sheet grows for what is entered past its end", () => {
    const book = mount();
    act(() =>
      book.api().insertRowOrColumn("row", 7, 4, "rightbottom", { id: "s1" })
    );
    book.select([10, 10]);
    step(book, () => book.type("far"));
    expect(book.cell("s2", 10)?.v).toBe("far");
    book.select([11, 11]);
    step(book, () =>
      book.run((ctx) => pasteClipboardContent(ctx, "", "a\nb\nc"))
    );
    expect(book.cell("s1", 13)?.v).toBe("c");
    expect(book.cell("s2", 13)?.v).toBe("c");
  });

  it("cells inserted and deleted shift the cells of each sheet", () => {
    const book = mount();
    const cells = { row: [0, 0], column: [0, 0] };
    step(book, () =>
      book.run((ctx) => void runInsertDelete(ctx, "insert", "shiftDown", cells))
    );
    const values = (id: string) =>
      [0, 1, 2, 3, 4].map((r) => book.cell(id, r)?.v ?? null);
    expect(values("s1")).toEqual([null, 1, 2, 2, "x"]);
    expect(values("s2")).toEqual([null, 5, 45000, "keep", 10]);
    expect(book.cell("s2", 4)?.f).toBe("=A2*2");
    step(book, () =>
      book.run((ctx) => void runInsertDelete(ctx, "delete", "shiftUp", cells))
    );
    expect(values("s2")).toEqual([5, 45000, "keep", 10, null]);
  });

  it("sorted and moved cells of the active sheet replace none", () => {
    const book = mount();
    const before = [0, 1, 2, 3].map((r) => book.cell("s2", r));
    book.select([0, 1]);
    book.run((ctx) => void sortSelection(ctx, false));
    book.run((ctx) => {
      moveCellRange(
        ctx,
        { sheetId: "s1", range: { row: [3, 3], column: [0, 0] } },
        { sheetId: "s1", row: 5, column: 1 }
      );
    });
    expect(book.cell("s1", 0)?.v).toBe(2);
    expect(book.cell("s1", 5, 1)?.v).toBe("x");
    expect([0, 1, 2, 3].map((r) => book.cell("s2", r))).toEqual(before);
    expect(book.cell("s2", 5, 1) ?? null).toBeNull();
  });

  it("a merge keeps the upper-left cell of each sheet", () => {
    const book = mount();
    step(book, () =>
      book.run((ctx) =>
        mergeCells(ctx, "s1", [{ row: [4, 4], column: [0, 1] }], "merge-all")
      )
    );
    expect(book.config("s2")?.merge).toEqual({
      "4_0": { r: 4, c: 0, rs: 1, cs: 2 },
    });
    book.run((ctx) =>
      mergeCells(ctx, "s1", [{ row: [0, 0], column: [0, 1] }], "merge-all")
    );
    expect(book.cell("s2", 0)).toMatchObject({ v: 5, mc: { rs: 1, cs: 2 } });
    expect(book.cell("s2", 0, 1)).toEqual({ mc: { r: 0, c: 0 } });
  });

  it("a protected sheet of the group takes no edit of locked cells", () => {
    const book = mount({
      authority: { sheet: 1, selectLockedCells: 1, selectunLockedCells: 1 },
    });
    act(() =>
      book.api().setContext(
        (ctx) => {
          ctx.luckysheetfile[1].data![1][0]!.lo = 0;
        },
        { noHistory: true }
      )
    );
    const before = [0, 1, 2, 3].map((r) => book.cell("s2", r));
    book.select([0, 3]);
    book.press("b", { keyCode: 66, ctrlKey: true });
    expect(book.cell("s1", 0)?.bl).toBe(1);
    book.run((ctx) => coreApi.setRowHeight(ctx, { 1: 50 }, {}, true));
    book.run((ctx) =>
      mergeCells(ctx, "s1", [{ row: [4, 4], column: [0, 1] }], "merge-all")
    );
    expect([0, 1, 2, 3].map((r) => book.cell("s2", r))).toEqual(before);
    expect(book.config("s2")?.rowlen).toBeUndefined();
    expect(book.config("s2")?.merge).toBeUndefined();
    book.run((ctx) => {
      updateCell(ctx, 0, 0, null, "8");
      updateCell(ctx, 1, 0, null, "45001");
    });
    expect(book.cell("s2", 0)).toEqual(before[0]);
    expect(book.cell("s2", 1)).toMatchObject({
      v: 45001,
      m: "2023-03-16",
      lo: 0,
    });
  });
});
