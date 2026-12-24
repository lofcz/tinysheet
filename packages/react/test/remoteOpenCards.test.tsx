import { act, fireEvent, render } from "@testing-library/react";
import React from "react";
import {
  editComment,
  openThreadedCommentCard,
  showLinkCard,
} from "@lofcz/tinysheet-core";
import type { Context, Op } from "@lofcz/tinysheet-core";
import { Workbook, WorkbookInstance } from "../src";

const cell = (r: number, note?: string) => ({
  r,
  c: 1,
  v: { v: r, m: String(r), ...(note ? { ps: { value: note } } : null) },
});

function mount() {
  const ref = React.createRef<WorkbookInstance>();
  const sent: Op[][] = [];
  const { container } = render(
    <Workbook
      ref={ref}
      lang="en"
      onOp={(ops) => sent.push(ops)}
      data={[
        {
          name: "S",
          id: "s",
          order: 0,
          status: 1,
          row: 12,
          column: 6,
          celldata: [cell(2, "other"), cell(3, "old")],
        },
      ]}
    />
  );
  const api = () => ref.current!;
  act(() => api().setSelection([{ row: [3, 3], column: [1, 1] }]));
  sent.length = 0;
  return {
    sent,
    sheet: () => api().getSheet(),
    all: <T extends Element>(selector: string) =>
      Array.from(container.querySelectorAll<T>(selector)),
    run: (recipe: (ctx: Context) => void) =>
      act(() => api().setContext(recipe)),
    /** another editor inserts a row above */
    insertRow: () =>
      act(() =>
        api().applyOp([
          {
            op: "insertRowCol",
            id: "s",
            path: [],
            value: {
              type: "row",
              index: 0,
              count: 1,
              direction: "lefttop",
              id: "s",
            },
          },
        ])
      ),
  };
}

describe("rows of another editor while something is written", () => {
  it("a note is entered at its own cell and sent", () => {
    const view = mount();
    view.run((ctx) => editComment(ctx, ctx.getRefs().globalCache, 3, 1));
    const [editor] = view.all<HTMLElement>(".fortune-note-editor");
    act(() => editor.focus());
    editor.textContent = "typed";
    fireEvent.input(editor);
    view.insertRow();
    const { data } = view.sheet();
    expect(data![3][1]!.ps!.value).toBe("other");
    expect(data![4][1]!.ps!.value).toBe("typed");
    expect(JSON.stringify(view.sent)).toContain("typed");
  });

  it("a link keeps what was typed and its cell", () => {
    const view = mount();
    view.run((ctx) => showLinkCard(ctx, 3, 1, true));
    fireEvent.change(view.all(".fortune-link-modify-input")[1], {
      target: { value: "https://example.com" },
    });
    view.insertRow();
    fireEvent.click(view.all(".fortune-link-dialog .ts-btn--primary")[0]);
    expect(Object.keys(view.sheet().hyperlink ?? {})).toEqual(["4_1"]);
  });

  it("a comment keeps what was typed and its cell", () => {
    const view = mount();
    view.run((ctx) => openThreadedCommentCard(ctx, 3, 1, "new"));
    const field = () =>
      view.all<HTMLTextAreaElement>(".fortune-mention-textarea")[0];
    fireEvent.change(field(), { target: { value: "hello" } });
    view.insertRow();
    expect(field().value).toBe("hello");
    fireEvent.keyDown(field(), { key: "Enter", ctrlKey: true });
    expect(
      view.sheet().threadedComments?.map(({ r, c, text }) => [r, c, text])
    ).toEqual([[4, 1, "hello"]]);
  });
});
