import { act, fireEvent, render } from "@testing-library/react";
import React from "react";
import type { Context } from "@lofcz/tinysheet-core";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";
import { showRibbonItem } from "./ribbonHelpers";

const num = (r: number, c: number, v: number, more: any = {}) => ({
  r,
  c,
  v: { v, m: String(v), ct: { fa: "General", t: "n" }, ...more },
});

function mount(sheet: any, props: any = {}) {
  const ref = React.createRef<WorkbookInstance>();
  const { container } = render(
    <Workbook
      ref={ref}
      lang="en"
      data={[{ name: "Sheet1", id: "s1", row: 8, column: 4, ...sheet }]}
      {...props}
    />
  );
  const api = () => ref.current!;
  const select = (...ranges: any[]) =>
    act(() => {
      (api() as any).setContext((ctx: Context) => {
        ctx.luckysheet_select_save = ranges.map((s) => ({
          row_focus: s.row[0],
          column_focus: s.column[0],
          ...s,
        }));
      });
    });
  const pick = (item: string, id: string) => {
    fireEvent.click(
      showRibbonItem(container, item)!.querySelector("[aria-haspopup]")!
    );
    fireEvent.click(document.querySelector(`[data-menu-id="${id}"]`)!);
  };
  const workbook = container.querySelector(".fortune-container")!;
  const menu = (key: string) => {
    fireEvent.keyDown(workbook, { key: "F10", shiftKey: true });
    fireEvent.click(
      container.querySelector(`.fortune-cell-menu [data-key^="${key}"]`)!
    );
  };
  const column = (c = 0) =>
    Array.from({ length: 8 }, (_x, r) => api().getCellValue(r, c)).filter(
      (v) => v != null
    );
  const undo = () => act(() => api().handleUndo());
  return { api, select, pick, menu, column, undo, workbook, container };
}

const rows = (a: number, b: number) => ({
  row: [a, b],
  column: [0, 3],
  row_select: true,
});

/** 1 to 6 in column A; the filter hides rows 3 and 4. */
const list = (config: any = {}) => ({
  celldata: [1, 2, 3, 4, 5, 6].map((v, r) => num(r, 0, v)),
  filter_select: { row: [0, 5], column: [0, 0] },
  filter: {
    0: {
      rowhidden: { 2: 0, 3: 0 },
      cindex: 0,
      str: 0,
      edr: 5,
      stc: 0,
      edc: 0,
    },
  },
  config: { rowhidden: { 2: 0, 3: 0 }, ...config },
});

type Book = ReturnType<typeof mount>;

const ways: [string, (book: Book) => void][] = [
  ["the ribbon", (book) => book.pick("cells-delete", "delete-rows")],
  [
    "the Delete dialog",
    (book) => {
      book.pick("cells-delete", "delete-cells");
      const dialog = document.querySelector(".fortune-modal-container")!;
      fireEvent.click(dialog.querySelectorAll("input[type=radio]")[2]);
      fireEvent.keyDown(dialog.querySelectorAll("input[type=radio]")[2], {
        key: "Enter",
      });
    },
  ],
  ["the context menu", (book) => book.menu("delete-")],
  [
    "Ctrl+-",
    (book) =>
      fireEvent.keyDown(book.workbook, {
        key: "-",
        code: "Minus",
        ctrlKey: true,
      }),
  ],
];

describe("deleting entire rows of a filtered list", () => {
  it.each(ways)("%s deletes the visible ones, in one undo step", (_n, run) => {
    const onOp = jest.fn();
    const book = mount(list(), { onOp });
    book.select(rows(1, 4));
    onOp.mockClear();
    run(book);
    expect(book.column()).toEqual([1, 3, 4, 6]);
    const deleted = onOp.mock.calls
      .flatMap(([ops]) => ops)
      .filter((op: any) => op.op === "deleteRowCol")
      .map((op: any) => [op.value.start, op.value.end]);
    expect(deleted).toEqual([
      [4, 4],
      [1, 1],
    ]);
    book.undo();
    expect(book.column()).toEqual([1, 2, 3, 4, 5, 6]);
  });

  it.each(ways)("%s: nothing goes when a row is read-only", (_n, run) => {
    const book = mount(list({ rowReadOnly: { 1: 1 } }));
    book.select(rows(1, 4));
    run(book);
    expect(book.column()).toEqual([1, 2, 3, 4, 5, 6]);
  });
});

describe("Clear All", () => {
  const sheet = (config: any = {}) => ({
    celldata: [num(0, 0, 1, { bl: 1, ps: { value: "note", isShow: false } })],
    hyperlink: { "0_0": { linkType: "webpage", linkAddress: "https://a.b" } },
    threadedComments: [
      {
        id: "t1",
        r: 0,
        c: 0,
        text: "hi",
        author: { id: "a", name: "A" },
        date: "2026-01-01T00:00:00Z",
        replies: [],
      },
    ],
    config,
  });
  const cell = { row: [0, 0], column: [0, 0] };
  const state = (book: Book) => {
    const s = book.api().getSheet() as any;
    const at = s.data?.[0]?.[0] ?? s.celldata?.[0]?.v;
    return {
      v: at?.v,
      bl: at?.bl,
      note: at?.ps?.value,
      links: Object.keys(s.hyperlink ?? {}).length,
      comments: s.threadedComments?.length ?? 0,
    };
  };

  it("clears nothing when the contents are refused", () => {
    const onCommentChange = jest.fn();
    const book = mount(sheet({ cellReadOnly: { "0_0": 1 } }), {
      hooks: { onCommentChange },
    });
    book.select(cell);
    const before = state(book);
    expect(before).toEqual({
      v: 1,
      bl: 1,
      note: "note",
      links: 1,
      comments: 1,
    });
    book.pick("clear-format", "clear-all");
    expect(state(book)).toEqual(before);
    expect(onCommentChange).not.toHaveBeenCalled();
  });

  it("clears everything otherwise", () => {
    const book = mount(sheet());
    book.select(cell);
    book.pick("clear-format", "clear-all");
    expect(state(book)).toEqual({
      v: undefined,
      bl: undefined,
      note: undefined,
      links: 0,
      comments: 0,
    });
  });
});
