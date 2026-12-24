import { act, fireEvent, render, waitFor } from "@testing-library/react";
import React from "react";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";

const openPictureMenu = (config: any) => {
  const ref = React.createRef<WorkbookInstance>();
  const src = "https://example.com/a.png";
  const picture = { id: "p", src, left: 0, top: 0, width: 10, height: 10 };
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
          images: [picture],
          config,
        },
      ]}
    />
  );
  act(() => {
    ref.current!.setSelection([{ row: [2, 2], column: [2, 2] }]);
  });
  fireEvent.contextMenu(container.querySelector("#p")!);
};

const enabledItems = async () => {
  await waitFor(() =>
    expect(document.querySelector("[role=menuitem]")).not.toBeNull()
  );
  return Array.from(document.querySelectorAll("[role=menuitem]")).filter(
    (el) => el.getAttribute("aria-disabled") !== "true"
  ).length;
};

// Excel: "Edit objects" decides about pictures, not the lock of a cell
it.each([
  [{ rowReadOnly: { 2: 1 } }, true],
  [{ authority: { sheet: 1, editObjects: 1 } }, true],
  [{ authority: { sheet: 1, editObjects: 0 } }, false],
])("the menu of a picture with %j", async (config, enabled) => {
  openPictureMenu(config);
  expect((await enabledItems()) > 0).toBe(enabled);
});
