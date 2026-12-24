import { act, fireEvent, render, screen } from "@testing-library/react";
import React from "react";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";

function mount(extra: any = {}) {
  const ref = React.createRef<WorkbookInstance>();
  const { container } = render(
    <>
      <input data-testid="host" />
      <Workbook
        ref={ref}
        lang="en"
        data={[
          { name: "Sheet1", id: "s1", order: 0, row: 10, column: 5, ...extra },
        ]}
      />
    </>
  );
  act(() => {
    ref.current!.setSelection([{ row: [0, 0], column: [0, 0] }]);
  });
  const one = (s: string) => container.querySelector(s) as HTMLElement;
  return { api: () => ref.current!, one, grid: one(".fortune-container") };
}

const undo = { key: "z", code: "KeyZ", keyCode: 90, ctrlKey: true };
const zoomIn = {
  key: "=",
  code: "Equal",
  keyCode: 187,
  which: 187,
  ctrlKey: true,
};

it("Ctrl+Z in a field of the ribbon does not undo the sheet", () => {
  const { api, one, grid } = mount();
  act(() => api().setCellValue(0, 0, "b"));
  const field = one(".fortune-ribbon-pane input");
  fireEvent.keyDown(field, undo);
  expect(api().getCellValue(0, 0)).toBe("b");
  fireEvent.keyDown(grid, undo);
  expect(api().getCellValue(0, 0)).toBeNull();
});

describe("keyboard zoom", () => {
  const zoomed = { zoomRatio: 1.5 };
  const zoom = (api: () => WorkbookInstance) => api().getSheet().zoomRatio ?? 1;

  it("belongs to the page outside of the workbook", () => {
    const { api } = mount(zoomed);
    expect(fireEvent.keyDown(screen.getByTestId("host"), zoomIn)).toBe(true);
    expect(zoom(api)).toBe(1.5);
  });

  it("is no undo step", () => {
    const { api, grid } = mount(zoomed);
    act(() => api().setCellValue(0, 0, "b"));
    expect(fireEvent.keyDown(grid, zoomIn)).toBe(false);
    expect(zoom(api)).toBe(1.6);
    fireEvent.keyDown(grid, undo);
    expect(zoom(api)).toBe(1.6);
    expect(api().getCellValue(0, 0)).toBeNull();
  });
});
