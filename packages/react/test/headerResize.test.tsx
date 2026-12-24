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
          celldata: [{ r: 0, c: 0, v: { v: "a", m: "a" } }],
          ...extra,
        },
      ]}
    />
  );
  act(() => {
    ref.current!.setSelection([{ row: [0, 0], column: [0, 0] }]);
  });
  const one = (s: string) => container.querySelector(s) as HTMLElement;
  const drag = (handle: string, dx: number, dy: number) => {
    fireEvent.mouseDown(one(handle), { clientX: 10, clientY: 10 });
    const to = { clientX: 10 + dx, clientY: 10 + dy };
    fireEvent.mouseMove(document, to);
    fireEvent.mouseUp(document, to);
  };
  return { api: () => ref.current!, one, drag };
}

const handles = [".fortune-cols-change-size", ".fortune-rows-change-size"];

describe("dragging a header border", () => {
  it.each(handles)("%s enters the text being typed", async (handle) => {
    const { api, one, drag } = mount();
    fireEvent.keyDown(one(".fortune-container"), { key: "F2", keyCode: 113 });
    const editor = one("#luckysheet-rich-text-editor");
    await waitFor(() => expect(editor.textContent).toBe("a"));
    editor.innerText = "typed";
    editor.textContent = "typed";
    drag(handle, 30, 30);
    expect(api().getCellValue(0, 0)).toBe("typed");
  });

  it.each(handles)("%s does nothing on a protected sheet", (handle) => {
    const { api, drag } = mount({
      config: { authority: { sheet: 1, formatRows: 0, formatColumns: 0 } },
    });
    const sizes = () => {
      const { config } = api().getSheet();
      return [config?.columnlen ?? {}, config?.rowlen ?? {}];
    };
    const before = JSON.stringify(sizes());
    drag(handle, 30, 30);
    expect(JSON.stringify(sizes())).toBe(before);
  });
});
