import { act, render, screen } from "@testing-library/react";
import { openFormatCells } from "@lofcz/tinysheet-core";
import React from "react";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";

it.each([
  [0, false],
  [1, true],
])("Locked and Hidden with protection %i", (sheet, disabled) => {
  const ref = React.createRef<WorkbookInstance>();
  render(
    <Workbook
      ref={ref}
      lang="en"
      data={[
        {
          name: "a",
          id: "a",
          celldata: [],
          config: { authority: { sheet, formatCells: 1 } as any },
        },
      ]}
    />
  );
  act(() =>
    ref.current!.setContext((ctx) => openFormatCells(ctx, "protection"))
  );
  const box = (name: string) =>
    screen.getByRole("checkbox", { name }) as HTMLInputElement;
  expect([box("Locked").disabled, box("Hidden").disabled]).toEqual([
    disabled,
    disabled,
  ]);
});
