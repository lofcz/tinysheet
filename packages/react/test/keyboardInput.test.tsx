import { act, fireEvent, render, waitFor } from "@testing-library/react";
import React from "react";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";

function mount(extra: any = {}) {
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
          row: 10,
          column: 5,
          celldata: [
            {
              r: 0,
              c: 0,
              v: { v: "a", m: "a", ct: { fa: "General", t: "g" } },
            },
          ],
          ...extra,
        },
      ]}
    />
  );
  act(() => {
    ref.current!.setSelection([{ row: [0, 0], column: [0, 0] }]);
  });
  const one = (s: string) => container.querySelector(s) as HTMLElement;
  return {
    api: () => ref.current!,
    one,
    key: (init: any, target = one(".fortune-container")) =>
      fireEvent.keyDown(target, init),
  };
}

describe("undo and redo on a QWERTZ keyboard", () => {
  it("Ctrl+Z undoes, Ctrl+Y redoes", () => {
    const { api, key } = mount();
    act(() => api().setCellValue(0, 0, "b"));
    key({ key: "z", code: "KeyY", keyCode: 90, ctrlKey: true });
    expect(api().getCellValue(0, 0)).toBe("a");
    key({ key: "y", code: "KeyZ", keyCode: 89, ctrlKey: true });
    expect(api().getCellValue(0, 0)).toBe("b");
  });
});

describe("text composition (IME)", () => {
  it.each(["Escape", "Enter"])(
    "%s in the cell editor belongs to the composition",
    async (name) => {
      const { one, key } = mount();
      key({ key: "F2", keyCode: 113 });
      const editor = one("#luckysheet-rich-text-editor");
      await waitFor(() => expect(editor.textContent).toBe("a"));
      const composing = new KeyboardEvent("keydown", {
        key: name,
        keyCode: 229,
        isComposing: true,
        bubbles: true,
        cancelable: true,
      });
      act(() => {
        editor.dispatchEvent(composing);
      });
      expect(composing.defaultPrevented).toBe(false);
      expect(editor.textContent).toBe("a");
      key({ key: "Escape", keyCode: 27 }, editor);
      await waitFor(() => expect(editor.textContent).toBe(""));
    }
  );

  const composing = (key: string) => ({ key, keyCode: 229, isComposing: true });

  it("Enter and Escape in the name box belong to the composition", () => {
    const { api, one, key } = mount();
    const box = one(".fortune-name-box") as HTMLInputElement;
    act(() => box.focus());
    fireEvent.change(box, { target: { value: "C3" } });
    expect(key(composing("Enter"), box)).toBe(true);
    expect(key(composing("Escape"), box)).toBe(true);
    expect(box.value).toBe("C3");
    expect(api().getSelection()![0].row).toEqual([0, 0]);
    key({ key: "Enter", keyCode: 13 }, box);
    expect(api().getSelection()![0]).toMatchObject({
      row: [2, 2],
      column: [2, 2],
    });
  });

  it("Enter and Escape in the search box belong to the composition", () => {
    const { api, one, key } = mount({
      celldata: [{ r: 2, c: 1, v: { v: "find me", m: "find me" } }],
    });
    key({ key: "f", code: "KeyF", keyCode: 70, ctrlKey: true });
    const box = () => one("#fortune-search-replace input") as HTMLInputElement;
    fireEvent.change(box(), { target: { value: "find" } });
    expect(key(composing("Enter"), box())).toBe(true);
    expect(api().getSelection()![0].row).toEqual([0, 0]);
    expect(key(composing("Escape"), box())).toBe(true);
    expect(box()).not.toBeNull();
    key({ key: "Enter", keyCode: 13 }, box());
    expect(api().getSelection()![0]).toMatchObject({
      row: [2, 2],
      column: [1, 1],
    });
    key({ key: "Escape", keyCode: 27 }, box());
    expect(box()).toBeNull();
  });
});
