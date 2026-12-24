import { act, fireEvent, render } from "@testing-library/react";
import React from "react";
import { handleCopy } from "@lofcz/tinysheet-core";
import type { Context } from "@lofcz/tinysheet-core";
import { Workbook, WorkbookInstance } from "../src";

it("the copy border has a size once columns are inserted before it", () => {
  const errors = jest.spyOn(console, "error").mockImplementation(() => {});
  const ref = React.createRef<WorkbookInstance>();
  const { container } = render(
    <Workbook
      ref={ref}
      lang="en"
      data={[{ name: "S", id: "s", order: 0, status: 1, row: 4, column: 4 }]}
    />
  );
  act(() =>
    ref.current!.setContext((ctx: Context) => {
      // the last column
      ctx.luckysheet_select_save = [{ row: [0, 3], column: [3, 3] }];
      handleCopy(ctx);
    })
  );
  act(() =>
    ref.current!.setContext((ctx: Context) => {
      ctx.luckysheet_select_save = [
        { row: [0, 3], column: [0, 1], column_select: true },
      ];
    })
  );
  const border = () =>
    container.querySelector<HTMLElement>(".fortune-selection-copy");
  expect(border()).not.toBeNull();
  fireEvent.keyDown(container.querySelector("#luckysheet-rich-text-editor")!, {
    key: "+",
    ctrlKey: true,
    code: "NumpadAdd",
  });
  expect(ref.current!.getSheet().data![0]).toHaveLength(6);
  expect(border()!.style.width).toMatch(/^\d+px$/);
  expect(
    errors.mock.calls.filter((call) => call.join(" ").includes("NaN"))
  ).toEqual([]);
  errors.mockRestore();
});
