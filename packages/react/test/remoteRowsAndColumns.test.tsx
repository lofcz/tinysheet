import { act, fireEvent, render } from "@testing-library/react";
import React from "react";
import type { Context, Op, Sheet } from "@lofcz/tinysheet-core";
import { Workbook, WorkbookInstance } from "../src";

const n = (r: number, c: number, v: number, f?: string) => ({
  r,
  c,
  v: { v, m: String(v), ct: { fa: "General", t: "n" }, ...(f ? { f } : null) },
});

/** An editor and another one that gets its changes. */
function mountTwo(sheets: () => Sheet[]) {
  const mine = React.createRef<WorkbookInstance>();
  const theirs = React.createRef<WorkbookInstance>();
  const sent: Op[][] = [];
  const { container } = render(
    <>
      <Workbook
        ref={mine}
        lang="en"
        data={sheets()}
        onOp={(ops) => sent.push(ops)}
      />
      <Workbook ref={theirs} lang="en" data={sheets()} />
    </>
  );
  const cells = (ref: typeof mine, id: string) =>
    ref
      .current!.getSheet({ id })
      .data!.map((row) => row.map((cell) => [cell?.f, cell?.v]));
  const send = () => {
    sent
      .splice(0)
      .forEach((ops) =>
        act(() => theirs.current!.applyOp(JSON.parse(JSON.stringify(ops))))
      );
    act(() => {
      mine.current!.flushRecalc();
      theirs.current!.flushRecalc();
    });
  };
  return {
    edit: (change: (api: WorkbookInstance) => void) => {
      act(() => change(mine.current!));
      send();
    },
    /** Ctrl+Plus / Ctrl+Minus on entire rows or columns */
    press: (
      key: "+" | "-",
      type: "row" | "column",
      [from, to]: [number, number],
      group?: string[]
    ) => {
      const { length } = cells(mine, "s1");
      const width = cells(mine, "s1")[0].length;
      act(() =>
        mine.current!.setContext((ctx: Context) => {
          ctx.luckysheet_select_save =
            type === "row"
              ? [{ row: [from, to], column: [0, width - 1], row_select: true }]
              : [
                  {
                    row: [0, length - 1],
                    column: [from, to],
                    column_select: true,
                  },
                ];
          ctx.groupedSheetIds = group;
        })
      );
      fireEvent.keyDown(
        container.querySelector("#luckysheet-rich-text-editor")!,
        { key, ctrlKey: true, code: key === "+" ? "NumpadAdd" : "Minus" }
      );
      send();
    },
    fills: (who: "mine" | "theirs") =>
      (who === "mine" ? mine : theirs)
        .current!.getSheet()
        .data!.map((row) => row.map((cell) => cell?.bg)),
    mine: (id = "s1") => cells(mine, id),
    theirs: (id = "s1") => cells(theirs, id),
  };
}

describe("rows and columns inserted for another editor", () => {
  const calcChain = (...cells: [number, number, string][]) =>
    cells.map(([r, c, id]) => ({ r, c, id }));

  it("the row of a formula keeps its length", () => {
    const view = mountTwo(() => [
      {
        name: "Sheet1",
        id: "s1",
        order: 0,
        status: 1,
        row: 4,
        column: 4,
        celldata: [n(0, 0, 3), n(0, 2, 6, "=A1*2"), n(0, 3, 9, "=A1*3")],
        calcChain: calcChain([0, 2, "s1"], [0, 3, "s1"]),
      },
    ]);
    view.press("+", "column", [1, 2]);
    expect(view.mine()[0]).toHaveLength(6);
    expect(view.theirs()).toEqual(view.mine());
    view.edit((api) => api.handleUndo());
    expect(view.theirs()).toEqual(view.mine());
    // deleted columns come back once
    view.press("-", "column", [1, 1]);
    view.edit((api) => api.handleUndo());
    expect(view.mine()[0]).toHaveLength(4);
    expect(view.theirs()).toEqual(view.mine());
  });

  it.each(["column", "row"] as const)(
    "blank cells of a %s come back without the fill of the one before",
    (type) => {
      const view = mountTwo(() => [
        {
          name: "Sheet1",
          id: "s1",
          order: 0,
          status: 1,
          row: 4,
          column: 4,
          celldata: [{ r: 0, c: 0, v: { v: 1, m: "1", bg: "#ff0000" } }],
        },
      ]);
      view.press("-", type, [1, 2]);
      view.edit((api) => api.handleUndo());
      expect(view.fills("mine").flat().filter(Boolean)).toHaveLength(1);
      expect(view.fills("theirs")).toEqual(view.fills("mine"));
    }
  );

  it("formulas calculate with the cells that came back", () => {
    const sheet = (id: string, order: number): Sheet => ({
      name: id,
      id,
      order,
      status: order ? 0 : 1,
      row: 4,
      column: 4,
      celldata: order ? [n(1, 1, 5, "=s1!A2")] : [n(1, 0, 5)],
      calcChain: order ? calcChain([1, 1, id]) : [],
    });
    const view = mountTwo(() => [sheet("s1", 0), sheet("s2", 1)]);
    view.edit((api) => api.activateSheet({ id: "s2" }));
    view.edit((api) => api.activateSheet({ id: "s1" }));
    view.press("-", "row", [1, 1], ["s1", "s2"]);
    expect(view.mine("s2")).toHaveLength(3);
    view.edit((api) => api.handleUndo());
    expect(view.mine("s2")[1][1]).toEqual(["=s1!A2", 5]);
    expect(view.theirs("s2")).toEqual(view.mine("s2"));
  });
});
