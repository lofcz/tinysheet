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

const listRule = {
  "3_1": {
    type: "dropdown",
    type2: "",
    value1: "one,two",
    value2: "",
    checked: false,
    remote: false,
    prohibitInput: false,
    hintShow: false,
    hintValue: "",
  },
};

function mount(dataVerification?: Record<string, unknown>) {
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
          celldata: [
            cell(2, "other"),
            cell(3, "old"),
            { r: 4, c: 1, v: { v: "below", m: "below" } },
            { r: 5, c: 1, v: { v: "apple", m: "apple" } },
          ],
          dataVerification,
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
    /** another editor deletes the row of the active cell */
    deleteRow: () =>
      act(() =>
        api().applyOp([
          {
            op: "deleteRowCol",
            id: "s",
            path: [],
            value: { type: "row", start: 3, end: 3, id: "s" },
          },
        ])
      ),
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

  describe.each([
    ["the pick list", ".fortune-pick-list", [], ".fortune-pick-list-item"],
    [
      "the list of a validation",
      "#luckysheet-dataVerification-dropdown-List",
      [listRule],
      "#luckysheet-dataVerification-dropdown-List [role=option]",
    ],
  ] as const)("%s", (_name, list, rules, option) => {
    const values = (view: ReturnType<typeof mount>) =>
      view.sheet().data!.map((row) => row[1]?.v ?? null);
    const open = () => {
      const view = mount(rules[0]);
      fireEvent.keyDown(view.all("#luckysheet-rich-text-editor")[0], {
        key: "ArrowDown",
        altKey: true,
      });
      expect(view.all(list)).toHaveLength(1);
      return view;
    };
    const pick = (view: ReturnType<typeof mount>) => {
      const [first] = view.all(option);
      if (first) fireEvent.click(first);
    };

    it("writes to no cell but its own when a row is inserted above", () => {
      const view = open();
      const before = values(view);
      view.insertRow();
      pick(view);
      const now = values(view);
      now.splice(4, 1);
      const rest = [null, ...before];
      rest.splice(4, 1);
      expect(now).toEqual(rest);
    });

    it("writes nothing when the row of its cell is deleted", () => {
      const view = open();
      const before = values(view);
      view.deleteRow();
      pick(view);
      expect(values(view)).toEqual(before.filter((_v, r) => r !== 3));
    });
  });
});
