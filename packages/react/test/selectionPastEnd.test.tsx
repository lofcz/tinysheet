import { act, fireEvent, render } from "@testing-library/react";
import { selectionCache } from "@lofcz/tinysheet-core";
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
HTMLElement.prototype.scrollIntoView = () => {};

function mount(sheet: any = {}) {
  const ref = React.createRef<WorkbookInstance>();
  const { container } = render(
    <Workbook
      ref={ref}
      lang="en"
      data={[
        { name: "a", id: "a", row: 10, column: 5, celldata: [], ...sheet },
      ]}
    />
  );
  const editor = () =>
    container.querySelector("#luckysheet-rich-text-editor") as HTMLElement;
  return {
    api: () => ref.current!,
    editor,
    enter: (text: string) => {
      act(() => editor().focus());
      fireEvent.keyDown(editor(), { key: "x", keyCode: 88 });
      editor().textContent = text;
      fireEvent.input(editor());
      fireEvent.keyDown(editor(), { key: "Enter", keyCode: 13 });
    },
  };
}
const at = (row: number[], column: number[]) => [{ row, column }] as any;

describe("a selection past the end of the sheet", () => {
  it("saved with the sheet starts at A1", () => {
    const { api, enter } = mount({
      luckysheet_select_save: at([50, 50], [50, 50]),
    });
    enter("7");
    expect(api().getCellValue(0, 0)).toBe(7);
  });

  it("a saved one in the sheet needs no active cell", () => {
    const { api, enter } = mount({
      luckysheet_select_save: at([2, 3], [1, 1]),
    });
    enter("7");
    expect(api().getCellValue(2, 1)).toBe(7);
  });

  it("of the host is refused", () => {
    const error = jest.spyOn(console, "error").mockImplementation(() => {});
    try {
      const { api, enter } = mount();
      act(() => api().setSelection(at([2, 2], [1, 1])));
      act(() => api().setSelection(at([50, 50], [1, 1])));
      enter("7");
      expect(api().getCellValue(2, 1)).toBe(7);
    } finally {
      error.mockRestore();
    }
  });

  it("ends with the sheet when it starts in it", () => {
    const { api } = mount();
    act(() => api().setSelection(at([2, 500], [1, 90])));
    expect(api().getSelection()).toEqual(at([2, 9], [1, 4]));
  });
});

it("text copied with a picture of itself is pasted as text", () => {
  const { api, editor } = mount();
  act(() => api().setSelection(at([3, 3], [3, 3])));
  act(() => editor().focus());
  selectionCache.isPasteAction = true;
  const data: Record<string, string> = {
    "text/plain": "hello",
    "text/html": "<html><body><p>hello</p></body></html>",
  };
  const e: any = new Event("paste", { bubbles: true, cancelable: true });
  e.clipboardData = {
    files: [new File(["x"], "image.png", { type: "image/png" })],
    items: [],
    types: ["text/plain", "text/html", "Files"],
    getData: (type: string) => data[type] ?? "",
  };
  act(() => {
    editor().dispatchEvent(e);
  });
  expect(api().getCellValue(3, 3)).toBe("hello");
});
