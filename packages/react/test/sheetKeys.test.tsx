import { act, fireEvent, render } from "@testing-library/react";
import React from "react";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";

const ids = ["s1", "s2", "s3", "s4"];

function mount() {
  const ref = React.createRef<WorkbookInstance>();
  const data = ids.map((id, order) => ({
    id,
    name: id,
    order,
    status: order === 0 ? 1 : 0,
    row: 10,
    column: 5,
    celldata: [{ r: 0, c: 0, v: { v: id, m: id } }],
  }));
  const { container } = render(<Workbook ref={ref} lang="en" data={data} />);
  const press = (key: string, init = {}) =>
    act(() => {
      const editor = container.querySelector(".luckysheet-cell-input")!;
      fireEvent.keyDown(editor, { key, code: key, ...init });
    });
  return { api: ref, press };
}

it("Ctrl+PageDown out of the group of sheets ends it", () => {
  const { api, press } = mount();
  act(() =>
    api.current!.setContext((ctx) => {
      ctx.groupedSheetIds = ["s1", "s2"];
    })
  );
  press("PageDown", { ctrlKey: true, keyCode: 34 });
  press("PageDown", { ctrlKey: true, keyCode: 34 });
  act(() => api.current!.setSelection([{ row: [0, 0], column: [0, 0] }]));
  press("Delete", { keyCode: 46 });
  expect(ids.map((id) => api.current!.getCellValue(0, 0, { id }))).toEqual([
    "s1",
    "s2",
    null,
    "s4",
  ]);
});

it("Ctrl+PageDown leaves the selected picture", () => {
  const { api, press } = mount();
  act(() =>
    api.current!.setContext((ctx) => {
      ctx.activeImg = "picture";
    })
  );
  press("PageDown", { ctrlKey: true, keyCode: 34 });
  act(() => api.current!.setSelection([{ row: [0, 0], column: [0, 0] }]));
  press("Delete", { keyCode: 46 });
  expect(api.current!.getCellValue(0, 0, { id: "s2" })).toBeNull();
});
