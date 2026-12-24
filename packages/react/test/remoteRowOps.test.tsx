import { act, render } from "@testing-library/react";
import React from "react";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";

const sheet = (extra: any = {}) => ({
  name: "Sheet1",
  id: "s1",
  order: 0,
  status: 1,
  row: 10,
  column: 5,
  celldata: [0, 1, 2, 3].map((r) => ({ r, c: 0, v: { v: r, m: `${r}` } })),
  ...extra,
});
function mount(extra: any = {}) {
  const ref = React.createRef<WorkbookInstance>();
  render(<Workbook ref={ref} lang="en" data={[sheet(extra)]} />);
  return {
    apply: (...ops: any[]) => act(() => ref.current!.applyOp(ops)),
    column: () =>
      ref.current!.getSheet({ id: "s1" }).data!.map((row) => row[0]?.v),
    sheets: () => ref.current!.getAllSheets().map((s) => s.id),
  };
}
const remove = {
  op: "deleteRowCol",
  id: "s1",
  path: [],
  value: { type: "row", start: 2, end: 2, id: "s1" },
};
const insert = {
  op: "insertRowCol",
  id: "s1",
  path: [],
  value: { type: "row", index: 2, count: 1, direction: "lefttop", id: "s1" },
};

describe("a change made by another editor is applied", () => {
  it.each([
    ["with read-only rows", { config: { rowReadOnly: { 2: 1 } } }],
    ["with read-only cells", { config: { cellReadOnly: { "2_0": 1 } } }],
    ["that is protected", { config: { authority: { sheet: 1 } } }],
  ])("to a sheet %s", (_name, extra) => {
    const view = mount(extra);
    view.apply(remove);
    expect(view.column().slice(0, 4)).toEqual([0, 1, 3, undefined]);
    expect(view.column()).toHaveLength(9);
    view.apply(insert);
    expect(view.column().slice(0, 4)).toEqual([0, 1, undefined, 3]);
  });

  it("to the sheets of a workbook with a protected structure", () => {
    const view = mount({ workbookProtection: { lockStructure: true } });
    view.apply({
      op: "addSheet",
      id: "s2",
      path: [],
      value: { name: "Sheet2", id: "s2", order: 1, celldata: [] },
    });
    expect(view.sheets()).toEqual(["s1", "s2"]);
    view.apply({ op: "deleteSheet", id: "s2", path: [], value: { id: "s2" } });
    expect(view.sheets()).toEqual(["s1"]);
  });
});
