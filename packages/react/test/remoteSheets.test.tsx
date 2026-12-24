import { act, render } from "@testing-library/react";
import React from "react";
import { deleteSheet } from "@lofcz/tinysheet-core";
import type { Op } from "@lofcz/tinysheet-core";
import { Workbook, WorkbookInstance } from "../src";
import { copySheetTabs } from "../src/components/SheetTab/activate";

const cell = (r: number, c: number, v: any) => ({
  r,
  c,
  v: { v, m: String(v), ct: { fa: "General", t: "n" } },
});
const book = () => [
  { name: "A", id: "a", order: 0, status: 1, row: 6, column: 4 },
  {
    name: "B",
    id: "b",
    order: 1,
    row: 6,
    column: 4,
    calcChain: [{ r: 1, c: 0, id: "b" }],
    celldata: [
      cell(0, 0, 5),
      { r: 1, c: 0, v: { v: 10, m: "10", f: "=A1*2" } },
      cell(5, 3, 7),
    ],
  },
];

/** Two editors of one workbook: the ops of the first go to the second. */
function editors() {
  const mine = React.createRef<WorkbookInstance>();
  const theirs = React.createRef<WorkbookInstance>();
  const sent: Op[][] = [];
  render(<Workbook ref={theirs} lang="en" data={book()} />);
  render(
    <Workbook
      ref={mine}
      lang="en"
      data={book()}
      onOp={(ops: Op[]) => sent.push(JSON.parse(JSON.stringify(ops)))}
    />
  );
  const send = () => {
    sent.splice(0).forEach((ops) => act(() => theirs.current!.applyOp(ops)));
  };
  const cellsOf = (ref: typeof mine) =>
    ref
      .current!.getAllSheets()
      .map(({ name, data }) => [
        name,
        data?.flatMap((row, r) =>
          row.flatMap((x, c) => (x ? [[r, c, x.f ?? x.v]] : []))
        ),
      ]);
  return { mine, theirs, send, cellsOf };
}

const CELLS = [
  [0, 0, 5],
  [1, 0, "=A1*2"],
  [5, 3, 7],
];

describe("sheets of another editor", () => {
  it("a copied sheet comes with its cells and formulas", () => {
    const { mine, theirs, send, cellsOf } = editors();
    act(() => mine.current!.activateSheet({ id: "b" }));
    act(() =>
      copySheetTabs(
        mine.current!.setContext,
        { undoList: [], redoList: [] },
        ["b"],
        null
      )
    );
    send();
    expect(cellsOf(theirs)[2]).toEqual(cellsOf(mine)[2]);
    expect(cellsOf(theirs)[2]).toEqual(["B (2)", CELLS]);

    const id = theirs.current!.getAllSheets()[2].id!;
    act(() => theirs.current!.setCellValue(0, 0, 50, { id }));
    expect(theirs.current!.getCellValue(1, 0, { id })).toBe(100);
  });

  it("a deleted sheet that is brought back has its cells", () => {
    const { mine, theirs, send, cellsOf } = editors();
    act(() => mine.current!.activateSheet({ id: "b" }));
    act(() =>
      mine.current!.setContext((ctx) => deleteSheet(ctx, "b"), {
        deleteSheetOp: { id: "b" },
      })
    );
    send();
    expect(cellsOf(theirs).map(([name]) => name)).toEqual(["A"]);

    act(() => mine.current!.handleUndo());
    send();
    expect(cellsOf(theirs)[1]).toEqual(["B", CELLS]);
  });
});
