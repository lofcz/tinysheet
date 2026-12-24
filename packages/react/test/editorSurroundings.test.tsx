import { act, fireEvent, render } from "@testing-library/react";
import React from "react";
import { selectionCache } from "@lofcz/tinysheet-core";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";

Object.defineProperty(HTMLElement.prototype, "innerText", {
  configurable: true,
  get(this: HTMLElement) {
    return this.textContent;
  },
  set(this: HTMLElement, text: string) {
    this.textContent = text;
  },
});
HTMLElement.prototype.scrollIntoView = () => {};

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

const CELL = "#luckysheet-rich-text-editor";
const BAR = "#luckysheet-functionbox-cell";

/** Text arrives; `key`: the key pressed before it, if any. */
function enter(el: HTMLElement, content: string, key?: any) {
  act(() => el.focus());
  if (key) fireEvent.keyDown(el, key);
  el.textContent = content;
  fireEvent.input(el);
}

const f2 = (view: ReturnType<typeof mount>) =>
  fireEvent.keyDown(view.one(".fortune-container"), {
    key: "F2",
    keyCode: 113,
  });
const picture = {
  id: "p",
  src: "data:image/png;base64,AA==",
  left: 200,
  top: 200,
  width: 20,
  height: 20,
};
const wait = (ms = 0) =>
  act(
    () =>
      new Promise<void>((r) => {
        setTimeout(r, ms);
      })
  );

describe("an open edit is entered", () => {
  const thread = {
    id: "t",
    r: 1,
    c: 1,
    text: "hello",
    author: { id: "u", name: "U" },
    created: "2026-01-01T00:00:00Z",
    replies: [],
  };
  const typing = (first: any = {}) => {
    const view = mount([
      { ...first },
      { celldata: [text(3, 3, "keep")], threadedComments: [thread] },
    ]);
    view.select([3, 3]);
    f2(view);
    enter(view.one(CELL), "typed", { key: "d", keyCode: 68 });
    return view;
  };
  it("before going to a comment", async () => {
    const view = typing();
    act(() =>
      view.api().setContext((ctx) => {
        ctx.threadedCommentsPane = true;
      })
    );
    fireEvent.click(view.one("[data-thread-id=t]"));
    expect(view.value(3, 3)).toBe("typed");
    expect(view.value(3, 3, "s2")).toBe("keep");
    let update: any;
    act(() =>
      view.api().setContext((ctx) => {
        update = [...ctx.luckysheetCellUpdate];
      })
    );
    expect(update).toEqual([]);
  });
  it("before a picture is selected", () => {
    const view = typing({ images: [picture] });
    fireEvent.mouseDown(view.one("#p"), { button: 0 });
    expect(view.value(3, 3)).toBe("typed");
  });
  it("before a note is edited", () => {
    const view = typing({
      celldata: [
        {
          r: 1,
          c: 1,
          v: {
            v: 1,
            m: "1",
            ps: {
              value: "note",
              isShow: true,
              left: null,
              top: null,
              width: null,
              height: null,
            },
          },
        },
      ],
    });
    fireEvent.mouseDown(view.one(".fortune-note-editor"), { button: 0 });
    expect(view.value(3, 3)).toBe("typed");
  });
  it("before a link is followed", () => {
    const view = typing({
      hyperlink: { "1_1": { linkType: "sheet", linkAddress: "Sheet2" } },
      celldata: [text(1, 1, "go")],
    });
    act(() =>
      view.api().setContext((ctx) => {
        ctx.linkCard = {
          sheetId: "s1",
          r: 1,
          c: 1,
          rc: "1_1",
          originText: "go",
          originType: "sheet",
          originAddress: "Sheet2",
          position: { cellLeft: 0, cellBottom: 0 },
          isEditing: false,
        } as any;
      })
    );
    fireEvent.click(view.one(".link-content"));
    expect(view.api().getSheet().id).toBe("s2");
    expect(view.value(3, 3)).toBe("typed");
    expect(view.value(3, 3, "s2")).toBe("keep");
  });
});

it("undoing a picture gives the formula bar back", () => {
  const view = mount([{ celldata: [text(3, 3, "old")] }]);
  view.select([3, 3]);
  act(() =>
    view.api().setContext((ctx) => {
      ctx.insertedImgs = [picture as any];
      ctx.luckysheetfile[0].images = ctx.insertedImgs;
      ctx.activeImg = "p";
    })
  );
  act(() => view.api().handleUndo());
  expect(view.one("#luckysheet-modal-dialog-activeImage")).toBeNull();
  expect(view.one(BAR).textContent).toBe("old");
});

it("text copied with a picture of itself is not a picture", async () => {
  const view = mount([{}]);
  view.select([3, 3]);
  act(() => view.one(CELL).focus());
  selectionCache.isPasteAction = true;
  const png = new File(["x"], "image.gif", { type: "image/gif" });
  const data: any = {
    "text/plain": "hello",
    "text/html": "<html><body><p>hello</p></body></html>",
  };
  const e: any = new Event("paste", { bubbles: true, cancelable: true });
  e.clipboardData = {
    files: [png],
    items: [],
    types: ["text/plain", "text/html", "Files"],
    getData: (t: string) => data[t] ?? "",
  };
  act(() => {
    view.one(CELL).dispatchEvent(e);
  });
  await wait(100);
  const cell: any = view.api().getSheet({ id: "s1" }).data![3][3];
  expect(cell?.img).toBeUndefined();
});

it("a selected picture is let go on another sheet", () => {
  const view = mount([
    { images: [picture] },
    { celldata: [text(0, 0, "two")] },
  ]);
  fireEvent.mouseDown(view.one("#p"), { button: 0 });
  fireEvent.mouseUp(window);
  fireEvent.click(view.one('[data-sheet-id="s2"]'), { detail: 1 });
  view.select([0, 0]);
  expect(view.one(BAR).textContent).toBe("two");
});

it("a shown note follows its cell when a column gets wider", () => {
  const view = mount([
    {
      celldata: [
        {
          r: 1,
          c: 3,
          v: {
            v: 1,
            m: "1",
            ps: {
              value: "note",
              isShow: true,
              left: null,
              top: null,
              width: null,
              height: null,
            },
          },
        },
      ],
    },
  ]);
  const at = () => parseFloat(view.one(".fortune-note-box").style.left);
  const before = at();
  act(() => view.api().setColumnWidth({ 0: 300 }));
  expect(at()).toBeGreaterThan(before + 100);
});

it("typing with a picture selected leaves the cells alone", async () => {
  const view = mount([{ celldata: [text(3, 3, "old")], images: [picture] }]);
  view.select([3, 3]);
  fireEvent.mouseDown(view.one("#p"), { button: 0 });
  fireEvent.mouseUp(window);
  const cell = view.one(CELL);
  fireEvent.keyDown(cell, { key: "a", keyCode: 65 });
  const before = new InputEvent("beforeinput", {
    inputType: "insertText",
    data: "a",
    bubbles: true,
    cancelable: true,
  });
  act(() => {
    cell.dispatchEvent(before);
  });
  expect(before.defaultPrevented).toBe(true);
  fireEvent.keyDown(cell, { key: "Enter", keyCode: 13 });
  fireEvent.click(view.one("#luckysheet-modal-dialog-activeImage"));
  expect(view.value(3, 3)).toBe("old");
  // Delete is the picture's
  fireEvent.keyDown(cell, { key: "Delete", keyCode: 46 });
  expect(view.one(".luckysheet-modal-dialog")).toBeNull();
  expect(view.value(3, 3)).toBe("old");
  fireEvent.keyDown(cell, { key: "a", keyCode: 65 });
  expect(view.one(BAR).textContent).toBe("");
});
