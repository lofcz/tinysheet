import { fireEvent, render, waitFor } from "@testing-library/react";
import React from "react";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";
import { showRibbonItem } from "./ribbonHelpers";

function open(settings: any = {}) {
  const ref = React.createRef<WorkbookInstance>();
  const view = render(
    <Workbook
      ref={ref}
      lang="en"
      data={[
        {
          name: "Sheet1",
          id: "s1",
          celldata: [{ r: 0, c: 0, v: { v: 1, m: "1" } }],
          definedNames: [
            { name: "alpha", refersTo: "=Sheet1!$A$1" },
            { name: "beta", refersTo: "=Sheet1!$A$2" },
            { name: "gamma", refersTo: "=Sheet1!$A$3" },
          ],
        },
      ]}
      {...settings}
    />
  );
  fireEvent.click(
    showRibbonItem(view.container, "nameManager")!.querySelector("button")!
  );
  const dialog = () =>
    document.querySelector<HTMLElement>(".fortune-name-manager")!;
  const button = (label: string) =>
    Array.from(
      document.querySelectorAll<HTMLButtonElement>(".ts-dialog button")
    )
      .filter((b) => b.textContent === label)
      .pop()!;
  const row = (name: string) => view.getByText(name).closest("tr")!;
  const names = () =>
    (ref.current!.getSheet().definedNames ?? []).map((d) => d.name);
  return { ...view, ref, dialog, button, row, names };
}

it("a read-only workbook shows its names only", () => {
  const view = open({ allowEdit: false });
  fireEvent.click(view.row("beta"));
  ["New…", "Edit…", "Delete"].forEach((label) => {
    const b = Array.from(view.dialog().querySelectorAll("button")).find((x) =>
      x.textContent!.startsWith(label.replace("…", ""))
    )!;
    expect(b.disabled).toBe(true);
  });
  fireEvent.keyDown(view.row("beta"), { key: "Delete" });
  fireEvent.keyDown(view.row("beta"), { key: "Enter" });
  fireEvent.doubleClick(view.row("beta"));
  expect(document.querySelector(".fortune-name-editor")).toBeNull();
  expect(view.names()).toEqual(["alpha", "beta", "gamma"]);
});

it("Delete removes the selected name and selects the next", async () => {
  const view = open();
  fireEvent.click(view.row("beta"));
  view.row("beta").focus();
  fireEvent.keyDown(view.row("beta"), { key: "Delete" });
  await waitFor(() => expect(view.names()).toEqual(["alpha", "gamma"]));
  expect(view.row("gamma").getAttribute("aria-selected")).toBe("true");
  await waitFor(() => expect(document.activeElement).toBe(view.row("gamma")));
  // the last one: the name before it
  fireEvent.keyDown(view.row("gamma"), { key: "Delete" });
  await waitFor(() => expect(document.activeElement).toBe(view.row("alpha")));
});

it("the arrow keys select names and Enter edits one", () => {
  const view = open();
  view.row("alpha").focus();
  fireEvent.keyDown(view.row("alpha"), { key: "ArrowDown" });
  expect(document.activeElement).toBe(view.row("beta"));
  expect(view.row("beta").getAttribute("aria-selected")).toBe("true");
  fireEvent.keyDown(view.row("beta"), { key: "Enter" });
  const editor = document.querySelector(".fortune-name-editor")!;
  expect(editor.querySelector("input")!.value).toBe("beta");
  fireEvent.click(editor.querySelector("[data-dialog-close]")!);
  expect(document.activeElement).toBe(view.row("beta"));
});
