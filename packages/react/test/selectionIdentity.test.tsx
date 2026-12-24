import { act, render } from "@testing-library/react";
import React from "react";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";

it("new settings from the host are no new selection", () => {
  const ref = React.createRef<WorkbookInstance>();
  const afterSelectionChange = jest.fn();
  const data = [{ name: "Sheet1", id: "s1", order: 0, row: 10, column: 5 }];
  const book = (currency: string) => (
    <Workbook
      ref={ref}
      lang="en"
      data={data}
      currency={currency}
      hooks={{ afterSelectionChange }}
    />
  );
  const { rerender } = render(book("€"));
  act(() => {
    ref.current!.setSelection([{ row: [1, 2], column: [1, 1] }]);
  });
  afterSelectionChange.mockClear();
  rerender(book("$"));
  expect(afterSelectionChange).not.toHaveBeenCalled();
});
