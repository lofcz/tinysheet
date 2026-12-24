import { act, fireEvent } from "@testing-library/react";
import React from "react";
import { AdvancedFilter, DataTable } from "../src/components/CellTools";
import {
  CustomFilterDialog,
  Top10Dialog,
} from "../src/components/FilterOption/ConditionDialogs";
import { registerSheetOverlay } from "../src/extensions";
import { useDialog } from "../src/hooks/useDialog";
import { book, open, type } from "./dialogHelpers";

it("the Name Manager deletes only a name it shows", () => {
  const view = open([
    book({
      definedNames: [
        { name: "alpha", refersTo: "=Sheet1!$A$1" },
        { name: "beta", refersTo: "=Sheet1!$A$2" },
      ],
    }),
  ]);
  fireEvent.click(view.command("nameManager"));
  fireEvent.click(view.getByText("alpha"));
  type(document.querySelector(".fortune-name-manager-toolbar input")!, "beta");
  const remove = Array.from(
    document.querySelectorAll<HTMLButtonElement>(".fortune-name-manager button")
  ).find((b) => b.textContent === "Delete")!;
  expect(remove.disabled).toBe(true);
  fireEvent.click(remove);
  expect(view.sheet().definedNames).toHaveLength(2);
});

describe("OK changes no other sheet than the one the dialog was opened on", () => {
  const Open: React.FC<{ dialog: React.ReactNode }> = ({ dialog }) => {
    const { showDialog } = useDialog();
    React.useEffect(() => showDialog(dialog), [dialog, showDialog]);
    return null;
  };
  const show = (dialog: React.ReactNode) => {
    const overlay = () => <Open dialog={dialog} />;
    const off = registerSheetOverlay("testDialog", overlay);
    const list = { row: [0, 2], column: [0, 1] };
    const view = open([
      book(),
      { ...book(), name: "Two", id: "s2", order: 1, filter_select: list },
    ]);
    off();
    return view;
  };

  it.each([
    ["Top 10", <Top10Dialog key="dialog" col={0} />],
    [
      "Custom AutoFilter",
      <CustomFilterDialog
        key="dialog"
        col={0}
        startRow={0}
        endRow={2}
        kind="number"
      />,
    ],
    [
      "Data Table",
      <DataTable
        key="dialog"
        range={{ row: [0, 2], column: [0, 2] }}
        initial={{ rowInput: "E1", colInput: "E2" }}
      />,
    ],
    [
      "Advanced Filter",
      <AdvancedFilter
        key="dialog"
        initial={{
          action: "copy",
          list: "A1:B3",
          criteria: "",
          copyTo: "F1",
          unique: false,
        }}
      />,
    ],
  ])("%s", (_name, dialog) => {
    const view = show(dialog);
    act(() => view.ref.current!.activateSheet({ id: "s2" }));
    const before = JSON.parse(JSON.stringify(view.sheet("s2")));
    view.primary();
    expect(document.querySelector(".ts-dialog")).toBeNull();
    expect(JSON.parse(JSON.stringify(view.sheet("s2")))).toEqual(before);
  });
});
