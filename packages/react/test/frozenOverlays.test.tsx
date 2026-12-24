import { act, fireEvent, render, waitFor } from "@testing-library/react";
import React from "react";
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

// rows of 20px and columns of 74px; row 1 and column A frozen, scrolled by
// 300px down and 200px to the right
async function mount(extra: any = {}, props: any = {}) {
  const ref = React.createRef<WorkbookInstance>();
  const { container, unmount } = render(
    <Workbook
      ref={ref}
      lang="en"
      data={[
        {
          name: "Sheet1",
          id: "s1",
          order: 0,
          status: 1,
          row: 60,
          column: 20,
          defaultRowHeight: 19,
          defaultColWidth: 73,
          celldata: [],
          frozen: {
            type: "rangeBoth",
            range: { row_focus: 0, column_focus: 0 },
          },
          ...extra,
        },
      ]}
      {...props}
    />
  );
  const one = (s: string) => container.querySelector(s) as HTMLElement;
  const change = (recipe: (ctx: any) => void) =>
    act(() => ref.current!.setContext(recipe));
  const scroll = async () => {
    fireEvent.scroll(one(".luckysheet-scrollbar-y"), {
      target: { scrollTop: 300 },
    });
    fireEvent.scroll(one(".luckysheet-scrollbar-x"), {
      target: { scrollLeft: 200 },
    });
    await waitFor(() => expect(one(".fortune-cell-area").scrollTop).toBe(300));
  };
  await scroll();
  return { ref, one, change, unmount };
}
const at = (el: HTMLElement) => [el.style.left, el.style.top];
const text = (r: number, c: number, v: string) => ({
  r,
  c,
  v: { v, m: v, ct: { fa: "General", t: "g" } },
});

describe("in the frozen panes of a scrolled sheet", () => {
  const link = { linkType: "webpage", linkAddress: "example.com" };
  const card = (r: number, c: number, more: any = {}) => ({
    sheetId: "s1",
    r,
    c,
    rc: `${r}_${c}`,
    originText: "a",
    originType: "webpage",
    originAddress: "example.com",
    position: { cellLeft: c * 74, cellBottom: (r + 1) * 20 },
    isEditing: false,
    ...more,
  });

  it.each([
    [0, 0, "220px", "320px"],
    [0, 4, "316px", "320px"],
    [20, 0, "220px", "420px"],
    [20, 4, "316px", "420px"],
  ])("the card of a link in %i, %i is at the cell", async (r, c, left, top) => {
    const view = await mount({ hyperlink: { [`${r}_${c}`]: link } });
    view.change((ctx) => {
      ctx.linkCard = card(r, c);
    });
    expect(at(view.one(".link-toolbar"))).toEqual([left, top]);
    view.change((ctx) => {
      ctx.linkCard.isEditing = true;
    });
    expect(at(view.one(".fortune-link-dialog"))).toEqual([left, top]);
  });

  it("the outline of copied cells is around them", async () => {
    const view = await mount();
    view.change((ctx) => {
      ctx.luckysheet_selection_range = [{ row: [0, 0], column: [0, 0] }];
    });
    expect(at(view.one("#fortune-selection-copy > div"))).toEqual([
      "200px",
      "300px",
    ]);
  });

  it("another person's cell is marked where it is", async () => {
    const view = await mount();
    act(() =>
      view.ref.current!.addPresences([
        {
          sheetId: "s1",
          username: "Ann",
          color: "red",
          selection: { r: 0, c: 0 },
        },
      ])
    );
    expect(at(view.one(".fortune-presence-selection"))).toEqual([
      "200px",
      "298px",
    ]);
  });

  it("AutoComplete lists its values under the cell", async () => {
    const view = await mount({
      celldata: [text(0, 0, "x"), text(1, 0, "Apple"), text(2, 0, "Apricot")],
    });
    act(() =>
      view.ref.current!.setSelection([{ row: [0, 0], column: [0, 0] }])
    );
    fireEvent.keyDown(view.one(".fortune-container"), {
      key: "F2",
      keyCode: 113,
    });
    const editor = view.one("#luckysheet-rich-text-editor");
    editor.textContent = "Ap";
    fireEvent.input(editor);
    await waitFor(() =>
      expect(view.one(".fortune-autocomplete-list")).not.toBeNull()
    );
    expect(at(view.one(".fortune-autocomplete-list"))).toEqual([
      "200px",
      "320px",
    ]);
  });

  it("the sign of a blocked spill is beside its cell", async () => {
    const view = await mount({
      celldata: [text(1, 0, "x")],
    });
    act(() => view.ref.current!.setCellValue(0, 0, "=SEQUENCE(3)"));
    act(() =>
      view.ref.current!.setSelection([{ row: [0, 0], column: [0, 0] }])
    );
    await waitFor(() =>
      expect(view.one(".fortune-spill-error")).not.toBeNull()
    );
    expect(at(view.one(".fortune-spill-error"))).toEqual(["276px", "301px"]);
  });
});

describe("the grid's own controls", () => {
  it("the right button neither fills nor moves the selection", async () => {
    const view = await mount();
    const state = () => {
      let out: any;
      view.change((ctx) => {
        out = [
          !!ctx.luckysheet_cell_selected_extend,
          !!ctx.luckysheet_cell_selected_move,
        ];
      });
      return out;
    };
    fireEvent.mouseDown(view.one(".luckysheet-cs-draghandle-top"), {
      button: 2,
    });
    fireEvent.mouseDown(view.one(".luckysheet-cs-fillhandle"), { button: 2 });
    expect(state()).toEqual([false, false]);
  });

  it("answer to the keyboard", async () => {
    const view = await mount();
    const press = (el: HTMLElement, key: string) =>
      fireEvent.keyDown(el, { key });
    const selection = () =>
      view.ref.current!.getSelection()!.map((s) => [...s.row, ...s.column]);
    press(view.one(".fortune-left-top"), "Enter");
    expect(selection()).toEqual([[0, 59, 0, 19]]);
    const [add, top] = Array.from(
      view
        .one("#luckysheet-bottom-controll-row")
        .querySelectorAll<HTMLElement>(".fortune-add-row-button")
    );
    const field = view.one("#luckysheet-bottom-controll-row input");
    fireEvent.change(field, { target: { value: "3" } });
    press(field, "Enter");
    expect(view.ref.current!.getSheet().data!.length).toBe(63);
    press(add, " ");
    expect(view.ref.current!.getSheet().data!.length).toBe(66);
    press(top, "Enter");
    let scrollTop;
    view.change((ctx) => {
      ({ scrollTop } = ctx);
    });
    expect(scrollTop).toBe(0);
  });

  it("a double-click on the border of filtered rows keeps them hidden", async () => {
    const view = await mount({
      config: { rowhidden: { 2: 0, 5: 0 } },
      filter_select: { row: [0, 9], column: [0, 0] },
      filter: { 0: { cindex: 0, rowhidden: { 2: 0 }, str: 0, edr: 9 } },
      frozen: undefined,
    });
    fireEvent.scroll(view.one(".luckysheet-scrollbar-y"), {
      target: { scrollTop: 0 },
    });
    await waitFor(() =>
      expect(view.one(".fortune-cell-area").scrollTop).toBe(0)
    );
    const header = view.one(".fortune-row-header");
    const unhide = (y: number) => {
      fireEvent.mouseMove(header, { clientX: 5, clientY: y });
      fireEvent.doubleClick(view.one(".fortune-rows-change-size"));
      return Object.keys(view.ref.current!.getSheet().config!.rowhidden!);
    };
    // just below the double line of row 3, then of row 6
    expect(unhide(42)).toEqual(["2", "5"]);
    expect(unhide(82)).toEqual(["2"]);
  });
});

describe("the card of a link", () => {
  const open = async (extra: any = {}, change?: any) => {
    const view = await mount({
      hyperlink: {
        "3_1": { linkType: "webpage", linkAddress: "example.com" },
      },
      frozen: undefined,
      ...extra,
    });
    view.change((ctx) => {
      ctx.linkCard = {
        sheetId: "s1",
        r: 3,
        c: 1,
        rc: "3_1",
        originText: "a",
        originType: "webpage",
        originAddress: "example.com",
        position: { cellLeft: 74, cellBottom: 80 },
        isEditing: false,
        ...change,
      };
    });
    return view;
  };
  const buttons = (view: any) =>
    view.one(".link-toolbar").querySelectorAll("button").length;

  it("offers no change of a read-only cell", async () => {
    expect(buttons(await open())).toBe(3);
    expect(buttons(await open({ config: { rowReadOnly: { 3: 1 } } }))).toBe(1);
    expect(buttons(await open({ config: { authority: { sheet: 1 } } }))).toBe(
      1
    );
  });

  it("opens the link with Enter", async () => {
    const spy = jest.spyOn(window, "open").mockImplementation(() => null);
    try {
      const view = await open();
      fireEvent.keyDown(view.one(".link-content"), { key: "Enter" });
      expect(spy).toHaveBeenCalledWith(
        "https://example.com",
        "_blank",
        "noopener"
      );
    } finally {
      spy.mockRestore();
    }
  });

  it("copies the address without a clipboard too", async () => {
    const view = await open();
    fireEvent.click(view.one(".link-toolbar").querySelectorAll("button")[0]);
    expect(view.one(".link-toolbar")).toBeNull();
  });

  it("the picker of its cells closes with Enter and Escape", async () => {
    const picking = {
      isEditing: true,
      originType: "cellrange",
      originAddress: "A1",
      selectingCellRange: true,
    };
    const view = await open({}, picking);
    const field = () => view.one(".range-selection-input") as HTMLInputElement;
    expect(document.activeElement).toBe(field());
    fireEvent.change(field(), { target: { value: "B2" } });
    fireEvent.keyDown(field(), { key: "Escape" });
    expect(field()).toBeNull();
    const address = () =>
      (
        view
          .one(".fortune-link-dialog")
          .querySelectorAll("input")[1] as HTMLInputElement
      ).value;
    expect(address()).toBe("A1");
    fireEvent.click(view.one(".fortune-link-modify-cell-selector"));
    fireEvent.change(field(), { target: { value: "D4" } });
    fireEvent.click(view.one(".range-selection-modal .ts-dialog-close"));
    expect(address()).toBe("A1");
    fireEvent.click(view.one(".fortune-link-modify-cell-selector"));
    fireEvent.change(field(), { target: { value: "C3" } });
    fireEvent.keyDown(field(), { key: "Enter" });
    expect(field()).toBeNull();
    expect(address()).toBe("C3");
  });
});

it("the menu of a picture stays closed in a read-only workbook", async () => {
  const images = [
    {
      id: "p",
      src: "data:image/png;base64,",
      left: 0,
      top: 0,
      width: 10,
      height: 10,
    },
  ];
  const view = await mount({ images }, { allowEdit: false });
  fireEvent.contextMenu(view.one("#p"));
  let menu;
  view.change((ctx) => {
    menu = { ...ctx.contextMenu };
  });
  expect(menu).toEqual({});
});

describe("notes and pictures of a scrolled sheet with frozen panes", () => {
  const picture = (id: string, left: number, top: number, more: any = {}) => ({
    id,
    src: "data:image/png;base64,",
    left,
    top,
    width: 20,
    height: 10,
    ...more,
  });
  // where an element is in the cell area, its wrappers included
  const place = (el: HTMLElement) => {
    let left = 0;
    let top = 0;
    for (
      let e: HTMLElement | null = el;
      e && !e.classList.contains("fortune-cell-area");
      e = e.parentElement
    ) {
      left += parseFloat(e.style.left) || 0;
      top += parseFloat(e.style.top) || 0;
    }
    return [left, top];
  };

  it("a note of a frozen cell is shown at it", async () => {
    const view = await mount({
      celldata: [
        {
          r: 0,
          c: 0,
          v: {
            v: "x",
            m: "x",
            ps: {
              left: 90,
              top: 4,
              width: 100,
              height: 60,
              value: "note",
              isShow: true,
            },
          },
        },
      ],
    });
    await waitFor(() => expect(view.one("#comment-box-0_0")).not.toBeNull());
    expect(place(view.one("#comment-box-0_0"))).toEqual([290, 304]);
  });

  it("a picture over frozen cells stays with them, others scroll", async () => {
    const view = await mount({
      images: [picture("frozen", 5, 5), picture("free", 400, 500)],
    });
    expect(place(view.one("#frozen"))).toEqual([205, 305]);
    expect(place(view.one("#free"))).toEqual([400, 500]);
    fireEvent.click(view.one("#frozen"));
    const active = view.one("#luckysheet-modal-dialog-activeImage");
    expect(place(active)).toEqual([205, 305]);
    expect(at(active)).toEqual(["5px", "5px"]);
  });

  it("a picture is worked with on the keyboard", async () => {
    const view = await mount({
      images: [picture("a", 400, 500), picture("b", 450, 500)],
      // the active cell being read-only does not matter
      config: { rowReadOnly: { 0: 1 } },
      frozen: undefined,
    });
    const editor = view.one("#luckysheet-rich-text-editor");
    const press = (key: string, init: any = {}) =>
      fireEvent.keyDown(document.activeElement!, { key, ...init });
    const active = () => view.one("#luckysheet-modal-dialog-activeImage");
    act(() =>
      view.ref.current!.setSelection([{ row: [0, 0], column: [0, 0] }])
    );
    act(() => view.one("#a").focus());
    press("Enter");
    expect(at(active())).toEqual(["400px", "500px"]);
    expect(document.activeElement).toBe(editor);
    press("ArrowRight");
    press("ArrowUp", { shiftKey: true });
    expect(at(active())).toEqual(["401px", "490px"]);
    expect(view.ref.current!.getSelection()).toEqual([
      { row: [0, 0], column: [0, 0] },
    ]);
    act(() => view.ref.current!.handleUndo());
    expect(at(active())).toEqual(["401px", "500px"]);
    press("Escape");
    expect(active()).toBeNull();
    fireEvent.click(view.one("#a"));
    editor.focus();
    press("Delete");
    expect(view.ref.current!.getSheet().images!.map((i) => i.id)).toEqual([
      "b",
    ]);
  });

  it("keys change no picture of a read-only workbook", async () => {
    const view = await mount(
      { images: [picture("a", 400, 500)], frozen: undefined },
      { allowEdit: false }
    );
    fireEvent.click(view.one("#a"));
    const editor = view.one("#luckysheet-rich-text-editor");
    act(() => editor.focus());
    fireEvent.keyDown(editor, { key: "ArrowRight" });
    fireEvent.keyDown(editor, { key: "Delete" });
    expect(view.ref.current!.getSheet().images).toEqual([
      expect.objectContaining({ id: "a", left: 400 }),
    ]);
  });

  it("only the left button drags a note", async () => {
    const view = await mount({
      frozen: undefined,
      celldata: [
        {
          r: 20,
          c: 4,
          v: { ps: { left: 400, top: 420, value: "n", isShow: true } },
        },
      ],
    });
    await waitFor(() => expect(view.one("#comment-box-20_4")).not.toBeNull());
    const moving = () => {
      let id;
      view.change((ctx) => {
        id = ctx.getRefs().globalCache.commentBox?.movingId;
      });
      return id;
    };
    fireEvent.mouseDown(view.one("#comment-box-20_4"), { button: 2 });
    expect(moving()).toBeUndefined();
    fireEvent.mouseDown(view.one("#comment-box-20_4"), { button: 0 });
    expect(moving()).toBe("comment-box-20_4");
  });
});

describe("pressing the border of a header", () => {
  const sides = [
    ["column", ".fortune-col-header", ".fortune-cols-change-size", "clientX"],
    ["row", ".fortune-row-header", ".fortune-rows-change-size", "clientY"],
  ] as const;

  const state = (view: any) => {
    let out: any;
    view.change((ctx: any) => {
      out = {
        column: !!ctx.luckysheet_cols_change_size,
        row: !!ctx.luckysheet_rows_change_size,
        // on the screen, of borders in sight
        edge: {
          column: ctx.visibledatacolumn[5] - ctx.scrollLeft,
          row: ctx.visibledatarow[20] - ctx.scrollTop,
        },
        selected: ctx.luckysheet_select_save.map(({ row, column }: any) => [
          row[0],
          column[0],
        ]),
      };
    });
    return out;
  };

  it.each(sides)(
    "resizes the %s before the handle is drawn",
    async (side, header, _handle, axis) => {
      const view = await mount({ frozen: undefined });
      const { edge, selected } = state(view);
      fireEvent.mouseDown(view.one(header), { button: 0, [axis]: edge[side] });
      expect(state(view)[side]).toBe(true);
      expect(state(view).selected).toEqual(selected);
    }
  );

  it.each(sides)(
    "resizes no %s with the right button",
    async (side, header, handle, axis) => {
      const view = await mount({ frozen: undefined });
      const at = { [axis]: state(view).edge[side] };
      fireEvent.mouseMove(view.one(header), at);
      fireEvent.mouseDown(view.one(handle), { button: 2, ...at });
      expect(state(view)[side]).toBe(false);
    }
  );
});
