import { render } from "@testing-library/react";
import React from "react";
import Workbook from "../src/components/Workbook";
import { joinSpans } from "../src/components/SheetOverlay/spans";
const tabs = (c: HTMLElement) =>
  Array.from(c.querySelectorAll(".luckysheet-sheets-item")).map(
    (x) => x.textContent
  );
describe("a workbook opens", () => {
  it("without sheets, and shows them once there are some", () => {
    const { container, rerender } = render(<Workbook lang="en" data={[]} />);
    rerender(<Workbook lang="en" data={[{ name: "First" }]} />);
    expect(tabs(container)).toEqual(["First"]);
    expect(container.querySelector(".fortune-cell-area")).not.toBeNull();
  });

  it("with hidden sheets only, one of them shown", () => {
    const { container } = render(
      <Workbook
        lang="en"
        data={[
          { name: "A", id: "a", hide: 1, celldata: [] },
          { name: "B", id: "b", hide: 1, status: 1, celldata: [] },
        ]}
      />
    );
    expect(container.querySelector(".fortune-cell-area")).not.toBeNull();
    const shown = Array.from(
      container.querySelectorAll<HTMLElement>(".luckysheet-sheets-item")
    ).filter((tab) => tab.style.display !== "none");
    expect(shown.map((tab) => tab.dataset.sheetId)).toEqual(["b"]);
  });
});

it("selected headers are joined without listing every row", () => {
  expect(
    joinSpans([
      [9, 9],
      [2, 4],
      [0, 1],
      [3, 6],
      [8, 8],
    ])
  ).toEqual([
    [0, 6],
    [8, 9],
  ]);
  const start = performance.now();
  for (let i = 0; i < 200; i += 1)
    joinSpans([
      [0, 1048575],
      [5, 1048575],
    ]);
  expect(performance.now() - start).toBeLessThan(500);
});
