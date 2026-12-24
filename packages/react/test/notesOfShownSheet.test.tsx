import { act, render, waitFor } from "@testing-library/react";
import React from "react";
import { Workbook, WorkbookInstance } from "../src";

const note = (r: number, c: number) => ({
  r,
  c,
  v: { v: 1, m: "1", ps: { value: "n", isShow: true } },
});

it("a shown note past the end of the sheet shown before has a place", async () => {
  const errors = jest.spyOn(console, "error").mockImplementation(() => {});
  const ref = React.createRef<WorkbookInstance>();
  const { container } = render(
    <Workbook
      ref={ref}
      lang="en"
      data={[
        { name: "Short", id: "a", order: 0, status: 1, row: 4, column: 3 },
        {
          name: "Long",
          id: "b",
          order: 1,
          row: 30,
          column: 9,
          celldata: [note(1, 1), note(20, 7)],
        },
      ]}
    />
  );
  const boxes = () => container.querySelectorAll(".fortune-note-box").length;
  for (const id of ["b", "a", "b"]) {
    act(() => ref.current!.activateSheet({ id }));
    await waitFor(() => expect(boxes()).toBe(id === "b" ? 2 : 0));
  }
  // and only one, also when the sizes change
  act(() => ref.current!.setRowHeight({ 2: 50 }));
  act(() => ref.current!.setColumnWidth({ 2: 90 }));
  expect(boxes()).toBe(2);
  expect(
    errors.mock.calls.filter((call) => call.join(" ").includes("NaN"))
  ).toEqual([]);
  errors.mockRestore();
});
