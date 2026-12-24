import { act, fireEvent, render, waitFor } from "@testing-library/react";
import {
  addThreadedComment,
  cellFocus,
  createRangeHightlight,
  openThreadedCommentCard,
} from "@lofcz/tinysheet-core";
import React from "react";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";

// rows of 20px and columns of 74px; row 1 and column A frozen, scrolled by
// 300px down and 200px to the right
async function mount(extra: any = {}) {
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
    />
  );
  const one = (s: string) => container.querySelector(s) as HTMLElement;
  const change = (recipe: (ctx: any) => void) =>
    act(() => ref.current!.setContext(recipe));
  const select = (r: number, c: number) =>
    act(() => ref.current!.setSelection([{ row: [r, r], column: [c, c] }]));
  fireEvent.scroll(one(".luckysheet-scrollbar-y"), {
    target: { scrollTop: 300 },
  });
  fireEvent.scroll(one(".luckysheet-scrollbar-x"), {
    target: { scrollLeft: 200 },
  });
  await waitFor(() => expect(one(".fortune-cell-area").scrollTop).toBe(300));
  change((ctx) => {
    ctx.cellmainWidth = 800;
    ctx.cellmainHeight = 400;
  });
  one(".fortune-cell-area").getBoundingClientRect = () =>
    ({ left: 0, top: 0, width: 800, height: 400 }) as DOMRect;
  return { ref, container, one, change, select };
}
const px = (v: string) => parseFloat(v) || 0;
const at = ({ style }: HTMLElement) => [
  px(style.left) + px(style.marginLeft),
  px(style.top) + px(style.marginTop),
];
const text = (r: number, c: number, v: string) => ({
  r,
  c,
  v: { v, m: v, ct: { fa: "General", t: "g" } },
});

describe("in a scrolled sheet with frozen panes", () => {
  // 10px beside the cell, at least 4px inside the view
  it.each([
    [0, 0, 284, 304],
    [20, 0, 284, 400],
    [0, 4, 380, 304],
    [20, 4, 380, 400],
  ])("the comment card of %i, %i is beside the cell", async (r, c, x, y) => {
    const view = await mount();
    view.change((ctx) => openThreadedCommentCard(ctx, r, c, "new"));
    expect(at(view.one(".fortune-thread-card"))).toEqual([x, y]);
  });

  it.each([
    [0, 0, 37, 20],
    [20, 0, 37, 120],
    [0, 4, 133, 20],
  ])(
    "the menu key opens the menu under the cell %i, %i",
    async (r, c, x, y) => {
      const view = await mount();
      view.select(r, c);
      fireEvent.keyDown(view.one("#luckysheet-rich-text-editor"), {
        key: "F10",
        shiftKey: true,
      });
      let menu: any;
      view.change((ctx) => {
        menu = { ...ctx.contextMenu };
      });
      expect([menu.x, menu.y]).toEqual([x, y]);
    }
  );

  it("the pick list opens under a merged cell", async () => {
    const view = await mount({
      celldata: [
        { r: 1, c: 0, v: { mc: { r: 1, c: 0, rs: 2, cs: 1 } } },
        { r: 2, c: 0, v: { mc: { r: 1, c: 0 } } },
        text(0, 0, "Apple"),
      ],
      config: { merge: { "1_0": { r: 1, c: 0, rs: 2, cs: 1 } } },
      frozen: {
        type: "rangeBoth",
        range: { row_focus: 3, column_focus: 0 },
      },
    });
    act(() =>
      view.ref.current!.setSelection([{ row: [1, 2], column: [0, 0] }])
    );
    fireEvent.keyDown(view.one("#luckysheet-rich-text-editor"), {
      key: "ArrowDown",
      altKey: true,
    });
    const list = view.one(".fortune-pick-list");
    expect(list).not.toBeNull();
    expect(at(list)).toEqual([0, 60]);
  });

  it("the result of a command is beside its range", async () => {
    const view = await mount();
    view.change((ctx) => {
      ctx.cellToolsNotice = {
        id: 1,
        kind: "flashFill",
        count: 1,
        range: { row: [0, 0], column: [0, 0] },
      };
    });
    expect(at(view.one(".fortune-cell-tools-notice"))).toEqual([280, 300]);
  });

  it("the arrow, message and values of a list cell are at it", async () => {
    const view = await mount({
      dataVerification: {
        "0_0": {
          type: "dropdown",
          type2: "",
          value1: "a,b",
          value2: "",
          hintShow: true,
          hintValue: "pick",
        },
      },
    });
    view.select(0, 0);
    view.change((ctx) => cellFocus(ctx, 0, 0, false));
    const button = view.one("#luckysheet-dataVerification-dropdown-btn");
    expect(button.style.display).toBe("block");
    expect(at(button)).toEqual([254, 298]);
    expect(at(view.one("#luckysheet-dataVerification-showHintBox"))).toEqual([
      200, 320,
    ]);
    fireEvent.click(button);
    await waitFor(() =>
      expect(
        view.one("#luckysheet-dataVerification-dropdown-List")
      ).not.toBeNull()
    );
    expect(at(view.one("#luckysheet-dataVerification-dropdown-List"))).toEqual([
      200, 320,
    ]);
  });

  it("the references of a formula are marked at their cells", async () => {
    const view = await mount();
    const box = () => {
      const { style } = view.one("#fortune-formula-functionrange-highlight");
      return [style.left, style.top, style.width, style.height].map(px);
    };
    const mark = (ref: string) =>
      view.change((ctx) =>
        createRangeHightlight(
          ctx,
          `<span class="fortune-formula-functionrange-cell" rangeindex="0">${ref}</span>`
        )
      );
    mark("A1");
    expect(box()).toEqual([200, 300, 73, 19]);
    // scrolled under the frozen panes
    mark("B2");
    expect(
      view.one("#fortune-formula-functionrange-highlight").style.display
    ).toBe("none");
    mark("F21");
    expect(box()).toEqual([370, 400, 73, 19]);
  });

  it("page breaks are drawn in each pane", async () => {
    const view = await mount({
      pageSetup: { colBreaks: [5], rowBreaks: [20] },
      celldata: [text(0, 0, "x"), text(59, 19, "x")],
    });
    view.change((ctx) => {
      ctx.pageLayout = { shownBreakSheets: ["s1"] };
    });
    // where the row break is on the screen, per pane it shows in
    const lines = (axis: string, index: number) =>
      Array.from(
        view.container.querySelectorAll<HTMLElement>(
          `.fortune-page-break-${axis}[data-index="${index}"]`
        )
      ).map((line) => {
        const inner = line.parentElement!;
        const pane = inner.parentElement!;
        return {
          at: at(line).map((v, i) => v + at(inner)[i] + at(pane)[i]),
          pane: [...at(pane), px(pane.style.width), px(pane.style.height)],
        };
      });
    // below row 20 (400px): not in the frozen row
    expect(lines("row", 20).map(({ at: [, y], pane }) => [y, pane])).toEqual([
      [399, [274, 320, 726, 380]],
      [399, [200, 320, 74, 380]],
    ]);
    // right of column E (370px): in the frozen row too
    expect(lines("column", 5).map(({ at: [x], pane }) => [x, pane])).toEqual([
      [369, [274, 320, 726, 380]],
      [369, [274, 300, 726, 20]],
    ]);
  });
});

it("moving within several ranges closes the card of the cell left", async () => {
  const view = await mount();
  view.change((ctx) =>
    addThreadedComment(ctx, {
      r: 3,
      c: 3,
      text: "x",
      author: { id: "a", name: "A" },
    } as any)
  );
  act(() =>
    view.ref.current!.setSelection([
      { row: [1, 1], column: [1, 1] },
      { row: [3, 4], column: [3, 3] },
    ])
  );
  view.change((ctx) => openThreadedCommentCard(ctx, 3, 3, "view"));
  expect(view.one(".fortune-thread-card")).not.toBeNull();
  view.change((ctx) => {
    ctx.luckysheet_select_save[1].row_focus = 4;
  });
  expect(view.one(".fortune-thread-card")).toBeNull();
});
