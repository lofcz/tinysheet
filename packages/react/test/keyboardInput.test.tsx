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
});
