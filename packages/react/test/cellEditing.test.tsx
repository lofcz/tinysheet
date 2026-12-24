import { act, fireEvent, render, waitFor } from "@testing-library/react";
import React from "react";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";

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

function mount(sheet: any = {}, props: any = {}) {
  const ref = React.createRef<WorkbookInstance>();
  const { container } = render(
    <Workbook
      ref={ref}
      lang="en"
      data={[
        { name: "Sheet1", id: "s1", order: 0, row: 10, column: 5, ...sheet },
      ]}
      {...props}
    />
  );
  const one = (s: string) => container.querySelector(s) as HTMLElement;
  const select = (row: number[], column: number[]) =>
    act(() => ref.current!.setSelection([{ row, column }]));
  select([0, 0], [0, 0]);
  return {
    api: () => ref.current!,
    select,
    ranges: () =>
      ref.current!.getSelection()!.map((s) => [...s.row, ...s.column]),
    editor: one("#luckysheet-rich-text-editor"),
    bar: one("#luckysheet-functionbox-cell"),
    cancel: one(".fortune-fx-cancel"),
  };
}

/** What the browser does when text arrives in the focused editor. */
function insert(el: HTMLElement, text: string) {
  const init = { inputType: "insertText", data: text, bubbles: true };
  const before = new InputEvent("beforeinput", { ...init, cancelable: true });
  act(() => {
    el.dispatchEvent(before);
  });
  if (before.defaultPrevented) return;
  el.textContent += text;
  fireEvent(el, new InputEvent("input", init));
}

const enter = { key: "Enter", keyCode: 13 };

describe("text without a key that starts an edit", () => {
  it("Option+L (@) on a German Mac keyboard", async () => {
    const { api, editor, bar } = mount();
    fireEvent.keyDown(editor, { key: "@", keyCode: 76, altKey: true });
    insert(editor, "@");
    expect(editor.textContent).toBe("@");
    await waitFor(() => expect(bar.textContent).toBe("@"));
    fireEvent.keyDown(editor, { key: "x", keyCode: 88 });
    insert(editor, "x");
    fireEvent.keyDown(editor, enter);
    expect(api().getCellValue(0, 0)).toBe("@x");
  });

  it("replaces the cell's content", () => {
    const { api, editor } = mount({
      celldata: [{ r: 0, c: 0, v: { v: "old", m: "old" } }],
    });
    insert(editor, "😀");
    fireEvent.keyDown(editor, enter);
    expect(api().getCellValue(0, 0)).toBe("😀");
  });

  it("does nothing in a read-only workbook", () => {
    const { api, editor } = mount({}, { allowEdit: false });
    insert(editor, "x");
    expect(editor.textContent).toBe("");
    fireEvent.keyDown(editor, enter);
    expect(api().getCellValue(0, 0)).toBeNull();
  });
});

describe("cancelling an edit keeps the selection", () => {
  const start = () => {
    const book = mount();
    book.select([0, 4], [0, 1]);
    fireEvent.keyDown(book.editor, { key: "a", keyCode: 65 });
    book.editor.textContent = "a";
    fireEvent.input(book.editor);
    return book;
  };

  it("Esc in the cell", () => {
    const { editor, ranges } = start();
    fireEvent.keyDown(editor, { key: "Escape", keyCode: 27 });
    expect(ranges()).toEqual([[0, 4, 0, 1]]);
  });

  it("Esc in the formula bar", () => {
    const { bar, ranges } = start();
    fireEvent.keyDown(bar, { key: "Escape", keyCode: 27 });
    expect(ranges()).toEqual([[0, 4, 0, 1]]);
  });

  it("the Cancel button", () => {
    const { api, cancel, ranges } = start();
    fireEvent.click(cancel);
    expect(ranges()).toEqual([[0, 4, 0, 1]]);
    expect(api().getCellValue(0, 0)).toBeNull();
  });
});

it("digits entered as text stay text when they are edited", async () => {
  const { api, bar, editor } = mount({
    celldata: [
      {
        r: 0,
        c: 0,
        v: { v: "007", m: "007", ct: { fa: "@", t: "s" }, qp: 1 },
      },
    ],
  });
  expect(bar.textContent).toBe("'007");
  fireEvent.keyDown(editor, { key: "F2", keyCode: 113 });
  await waitFor(() => expect(editor.textContent).toBe("'007"));
  fireEvent.keyDown(editor, enter);
  expect(api().getCellValue(0, 0)).toBe("007");
});
