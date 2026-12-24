import { act, fireEvent, render, waitFor } from "@testing-library/react";
import React from "react";
import { protectionLocale } from "@lofcz/tinysheet-core";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";
import { showRibbonItem } from "./ribbonHelpers";

const t = protectionLocale({ lang: "en" });
const LONG = { timeout: 20000 };

function open(command: string, authority?: any) {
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
          ...(authority ? { config: { authority } } : {}),
        },
      ]}
    />
  );
  fireEvent.click(
    showRibbonItem(view.container, command)!.querySelector("button")!
  );
  const authorityNow = () => ref.current!.getSheet().config?.authority;
  return { ...view, ref, authorityNow };
}

const type = (el: HTMLElement, value: string) =>
  fireEvent.change(el, { target: { value } });
const settle = () => act(() => new Promise((r) => setTimeout(r, 0)));
/** Password hashes take many rounds: wait until all of them are done. */
const hashed = () => act(() => new Promise((r) => setTimeout(r, 6000)));

const ranges = [
  { name: "One", sqref: "$A$1" },
  { name: "Two", sqref: "$B$1:$B$3" },
];

describe("keys in the password and name fields", () => {
  it("Escape closes the dialog", () => {
    const { getByTestId, queryByTestId } = open("protection");
    fireEvent.keyDown(getByTestId("protection-password"), { key: "Escape" });
    expect(queryByTestId("protect-sheet-dialog")).toBeNull();
  });

  it("Enter confirms, but not while composing text", async () => {
    const { getByTestId, queryByTestId, authorityNow } = open("protection");
    const input = getByTestId("protection-password");
    fireEvent.keyDown(input, { key: "Enter", isComposing: true });
    expect(queryByTestId("protect-sheet-dialog")).toBeTruthy();
    fireEvent.keyDown(input, { key: "Enter" });
    await waitFor(() => expect(authorityNow()?.sheet).toBe(1));
  });
});

describe("Cancel while a password is being hashed", () => {
  it("leaves the sheet protected", async () => {
    const { getByTestId, getByText, authorityNow } = open("protection", {
      sheet: 1,
      legacyHash: "CBEB",
    });
    type(getByTestId("protection-password"), "test");
    fireEvent.click(getByTestId("protection-ok"));
    fireEvent.click(getByText(t.cancel));
    await settle();
    expect(authorityNow()?.sheet).toBe(1);
  });

  it("does not protect the sheet from Confirm Password", async () => {
    const { getByTestId, getByText, authorityNow } = open("protection");
    type(getByTestId("protection-password"), "a");
    fireEvent.click(getByTestId("protection-ok"));
    type(getByTestId("protection-password-confirm"), "a");
    fireEvent.click(getByTestId("protection-ok"));
    fireEvent.click(getByText(t.cancel));
    await hashed();
    expect(authorityNow()?.sheet).toBeUndefined();
    // back in Protect Sheet, whose password has the keyboard
    expect(document.activeElement).toBe(getByTestId("protection-password"));
  });
});

describe("Allow Edit Ranges", () => {
  const start = () =>
    open("allow-edit-ranges", { sheet: 0, allowRangeList: ranges });
  const names = (list?: any[]) => list?.map((r) => r.name);

  it("changes the ranges on OK, Cancel drops the changes", async () => {
    let view = start();
    fireEvent.click(
      view.getByText(t.deleteRange, { selector: ".ts-dialog *" })
    );
    expect(view.queryByText("One")).toBeNull();
    fireEvent.click(view.getByText(t.cancel));
    expect(names(view.authorityNow()?.allowRangeList)).toEqual(["One", "Two"]);
    view.unmount();

    view = start();
    fireEvent.click(
      view.getByText(t.deleteRange, { selector: ".ts-dialog *" })
    );
    fireEvent.click(view.getByTestId("protection-ok"));
    await waitFor(() =>
      expect(names(view.authorityNow()?.allowRangeList)).toEqual(["Two"])
    );
  });

  it("the form returns to the list with its X, Escape and Cancel", () => {
    const view = start();
    const back: ((form: HTMLElement) => void)[] = [
      (form) => fireEvent.click(form.querySelector("[data-dialog-close]")!),
      () =>
        fireEvent.keyDown(view.getByTestId("range-title"), { key: "Escape" }),
      () => fireEvent.click(view.getByText(t.cancel)),
    ];
    back.forEach((leave) => {
      fireEvent.click(view.getByText(t.modifyRange));
      expect(document.activeElement).toBe(view.getByTestId("range-title"));
      leave(view.getByTestId("edit-range-dialog"));
      const list = view.getByTestId("allow-edit-ranges-dialog");
      expect(list.contains(document.activeElement)).toBe(true);
    });
  });

  it("the list works from the keyboard", () => {
    const view = start();
    const row = (name: string) => view.getByText(name).closest("tr")!;
    row("One").focus();
    fireEvent.keyDown(row("One"), { key: "ArrowDown" });
    expect(document.activeElement).toBe(row("Two"));
    fireEvent.keyDown(row("Two"), { key: "Enter" });
    expect((view.getByTestId("range-title") as HTMLInputElement).value).toBe(
      "Two"
    );
  });

  it("cancelling a range drops its password hash", async () => {
    const view = start();
    fireEvent.click(view.getByText(t.modifyRange));
    type(view.getByTestId("range-title"), "Renamed");
    type(view.getByTestId("range-password"), "a");
    fireEvent.click(view.getByTestId("protection-ok"));
    fireEvent.click(view.getByText(t.cancel));
    await hashed();
    expect(view.queryByText("Renamed")).toBeNull();
    expect(view.getByText("One")).toBeTruthy();
  });
});

it("Tab on a protected sheet without unlocked cells moves right", async () => {
  const { container, ref } = open("protection", { sheet: 1 });
  act(() => ref.current!.setSelection([{ row: [0, 0], column: [0, 0] }]));
  fireEvent.keyDown(container.querySelector(".luckysheet-cell-input")!, {
    key: "Tab",
  });
  await waitFor(
    () => expect(ref.current!.getSelection()?.[0].column).toEqual([1, 1]),
    LONG
  );
});
