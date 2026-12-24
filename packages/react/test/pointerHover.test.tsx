import { act, fireEvent, render, waitFor } from "@testing-library/react";
import React from "react";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";

const rectOf = (left: number, top: number) =>
  ({ left, top, right: left, bottom: top, width: 0, height: 0 }) as DOMRect;

function mount(extra: any) {
  const ref = React.createRef<WorkbookInstance>();
  const { container } = render(
    <Workbook
      ref={ref}
      lang="en"
      data={[
        {
          name: "Sheet1",
          id: "s1",
          order: 0,
          row: 40,
          column: 8,
          defaultRowHeight: 19,
          defaultColWidth: 73,
          celldata: [],
          ...extra,
        },
      ]}
    />
  );
  const one = (s: string) => container.querySelector(s) as HTMLElement;
  one(".fortune-cell-area").getBoundingClientRect = () => rectOf(0, 0);
  return { ref, one };
}

describe("the comment preview", () => {
  const author = { id: "a", name: "Ann" };
  const thread = (r: number, c: number) => ({
    id: `t${r}`,
    r,
    c,
    author,
    created: new Date().toISOString(),
    text: "Hello",
    replies: [],
  });

  it("opens for the whole merged area", async () => {
    const { one } = mount({
      threadedComments: [thread(0, 0)],
      celldata: [
        { r: 0, c: 0, v: { v: "x", m: "x", mc: { r: 0, c: 0, rs: 1, cs: 2 } } },
        { r: 0, c: 1, v: { mc: { r: 0, c: 0 } } },
      ],
      config: { merge: { "0_0": { r: 0, c: 0, rs: 1, cs: 2 } } },
    });
    fireEvent.mouseMove(one(".fortune-cell-area"), {
      clientX: 100,
      clientY: 5,
    });
    await waitFor(() =>
      expect(one(".fortune-thread-card-preview")?.dataset.cell).toBe("0_0")
    );
  });

  it("opens in the frozen rows of a scrolled sheet", async () => {
    const { ref, one } = mount({
      threadedComments: [thread(1, 0)],
      frozen: { type: "rangeRow", range: { row_focus: 2, column_focus: 0 } },
    });
    act(() => {
      ref.current!.scroll({ scrollTop: 200 });
    });
    one(".fortune-cell-area").scrollTop = 200;
    fireEvent.mouseMove(one(".fortune-cell-area"), { clientX: 5, clientY: 25 });
    await waitFor(() =>
      expect(one(".fortune-thread-card-preview")?.dataset.cell).toBe("1_0")
    );
  });
});

describe("the menu arrow of a column header", () => {
  it("is missing on a read-only column only", () => {
    const { one } = mount({ config: { colReadOnly: { 1: 1 } } });
    const header = one(".fortune-col-header");
    fireEvent.mouseMove(header, { clientX: 20, clientY: 5 });
    expect(one(".header-arrow")).not.toBeNull();
    fireEvent.mouseMove(header, { clientX: 100, clientY: 5 });
    expect(one(".header-arrow")).toBeNull();
  });
});
