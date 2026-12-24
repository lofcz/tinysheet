import { act, fireEvent, render, waitFor } from "@testing-library/react";
import React from "react";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";

const line = (r: number, c: number, row: number) => ({
  r,
  c,
  f: `Sheet1!A${row}:C${row}`,
});

function mount(sparklineGroups: any[]) {
  const ref = React.createRef<WorkbookInstance>();
  const celldata = [];
  for (let r = 0; r < 6; r += 1)
    for (let c = 0; c < 3; c += 1)
      celldata.push({ r, c, v: { v: r + c, m: `${r + c}` } });
  const view = render(
    <Workbook
      ref={ref}
      lang="en"
      data={[{ name: "Sheet1", id: "s1", celldata, sparklineGroups }]}
    />
  );
  const groups = () => ref.current!.getSheet().sparklineGroups as any[];
  const command = (key: string, rows: [number, number]) => {
    act(() => ref.current!.setSelection([{ row: rows, column: [5, 5] }]));
    fireEvent.keyDown(view.container.querySelector(".fortune-container")!, {
      key: "F10",
      shiftKey: true,
    });
    const item = (k: string) =>
      view.container.querySelector<HTMLElement>(`[data-key="${k}"]`)!;
    fireEvent.click(item("sparkline"));
    fireEvent.click(item(key));
  };
  return { ...view, ref, groups, command };
}

describe("Edit Group Location & Data", () => {
  it("OK without a change keeps a group that is no block", async () => {
    const all = [
      { id: "g", type: "line", sparklines: [line(1, 5, 2), line(4, 5, 5)] },
      { id: "h", type: "column", sparklines: [line(2, 5, 3)] },
    ];
    const view = mount(all);
    view.command("sparkline-edit-group", [1, 1]);
    fireEvent.click(view.getByText("OK"));
    expect(document.querySelector(".fortune-sparkline-dialog")).toBeNull();
    await act(async () => {});
    expect(view.groups()).toEqual(all);
  });
});

describe("Sparkline Settings of several groups", () => {
  const two = [
    {
      id: "g",
      type: "line",
      colors: { series: "#FF0000", high: "#00FF00" },
      sparklines: [line(1, 5, 2)],
    },
    {
      id: "h",
      type: "column",
      rightToLeft: true,
      colors: { series: "#0000FF" },
      sparklines: [line(2, 5, 3)],
    },
  ];

  it("changes only the option that was changed", async () => {
    const view = mount(two);
    view.command("sparkline-settings", [1, 2]);
    fireEvent.click(view.getByLabelText("High Point"));
    fireEvent.click(view.getByText("OK"));
    await waitFor(() => expect(view.groups()[1].high).toBe(true));
    expect(view.groups()).toEqual([
      { ...two[0], high: true },
      { ...two[1], high: true },
    ]);
  });

  it("changes one colour of both", async () => {
    const view = mount(two);
    view.command("sparkline-settings", [1, 2]);
    fireEvent.change(view.getByLabelText("Marker Colour: Low Point"), {
      target: { value: "#123456" },
    });
    fireEvent.click(view.getByText("OK"));
    await waitFor(() =>
      expect(view.groups().map((g) => g.colors)).toEqual([
        { series: "#FF0000", high: "#00FF00", low: "#123456" },
        { series: "#0000FF", low: "#123456" },
      ])
    );
  });

  it("OK without a change is no step to undo", async () => {
    const view = mount(two);
    view.command("sparkline-settings", [1, 2]);
    fireEvent.click(view.getByText("OK"));
    await act(async () => {});
    expect(view.groups()).toEqual(two);
  });
});
