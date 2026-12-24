import { act, fireEvent, render } from "@testing-library/react";
import React from "react";
import { Workbook, WorkbookInstance } from "../src";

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

function editing(row: number) {
  const ref = React.createRef<WorkbookInstance>();
  const { container } = render(
    <Workbook
      ref={ref}
      lang="en"
      data={[
        { name: "Long", id: "a", order: 0, status: 1, row: 20, column: 4 },
        { name: "Short", id: "b", order: 1, status: 0, row: 5, column: 4 },
      ]}
    />
  );
  const api = () => ref.current!;
  act(() => api().setSelection([{ row: [row, row], column: [1, 1] }]));
  const input = container.querySelector<HTMLElement>(".luckysheet-cell-input")!;
  input.focus();
  fireEvent.keyDown(input, { key: "a", keyCode: 65 });
  input.textContent = "mine";
  fireEvent.input(input);
  return { api, input };
}

describe("a sheet the host shows during an entry", () => {
  it.each([3, 15])("activateSheet enters the text in row %i first", (row) => {
    const { api, input } = editing(row);
    act(() => api().activateSheet({ id: "b" }));
    expect(api().getSheet().id).toBe("b");
    expect(api().getCellValue(row, 1, { id: "a" })).toBe("mine");
    fireEvent.keyDown(input, { key: "Enter", keyCode: 13 });
    act(() => api().activateSheet({ id: "a" }));
    expect(api().getCellValue(3, 1, { id: "b" }) ?? null).toBeNull();
  });

  it("addSheet enters it first", () => {
    const { api, input } = editing(15);
    act(() => api().addSheet());
    const added = api().getSheet().id!;
    expect(["a", "b"]).not.toContain(added);
    fireEvent.keyDown(input, { key: "Enter", keyCode: 13 });
    expect(api().getCellValue(15, 1, { id: "a" })).toBe("mine");
    expect(api().getCellValue(15, 1, { id: added }) ?? null).toBeNull();
  });

  it("deleteSheet drops the entry of the sheet it deletes", () => {
    const { api, input } = editing(3);
    act(() => api().deleteSheet({ id: "a" }));
    fireEvent.keyDown(input, { key: "Enter", keyCode: 13 });
    expect(api().getCellValue(3, 1, { id: "b" }) ?? null).toBeNull();
  });
});
