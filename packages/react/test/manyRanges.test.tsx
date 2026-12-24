import { act, render } from "@testing-library/react";
import React from "react";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";

const ROWS = 6000;
const GRID = { width: 800, height: 400 };

beforeAll(() => {
  Object.defineProperty(HTMLElement.prototype, "clientHeight", {
    configurable: true,
    get: () => GRID.height,
  });
  Object.defineProperty(HTMLElement.prototype, "clientWidth", {
    configurable: true,
    get: () => GRID.width,
  });
});

function mount(sheet: any = {}) {
  const ref = React.createRef<WorkbookInstance>();
  const { container } = render(
    <Workbook
      ref={ref}
      lang="en"
      data={[
        { name: "a", id: "a", row: ROWS, column: 5, celldata: [], ...sheet },
      ]}
    />
  );
  const change = (recipe: (ctx: any) => void) =>
    act(() => ref.current!.setContext(recipe));
  return {
    change,
    selectEveryOther: (count: number) =>
      act(() =>
        ref.current!.setSelection(
          Array.from({ length: count }, (_, i) => ({
            row: [i * 2, i * 2],
            column: [1, 1],
          }))
        )
      ),
    tops: (selector: string) =>
      Array.from(container.querySelectorAll<HTMLElement>(selector)).map((el) =>
        parseFloat(el.style.top)
      ),
  };
}
const CELLS = ".luckysheet-cell-selected";
const HEADERS = ".fortune-row-header-selected";

describe("thousands of selected ranges (Go To Special)", () => {
  it("are drawn where the window is", () => {
    const { change, selectEveryOther, tops } = mount();
    selectEveryOther(ROWS / 2);
    expect(tops(CELLS).length).toBeLessThan(50);
    expect(tops(HEADERS).length).toBeLessThan(50);
    expect(Math.min(...tops(CELLS))).toBe(0);
    change((ctx) => {
      ctx.scrollTop = 20000;
    });
    [CELLS, HEADERS].forEach((selector) => {
      const shown = tops(selector).filter((top) => top < 20000 + GRID.height);
      expect(shown.length).toBeGreaterThan(5);
      expect(Math.min(...shown)).toBeGreaterThan(20000 - 40);
    });
  });

  it("are drawn in the frozen rows too", () => {
    const { change, selectEveryOther, tops } = mount({
      frozen: { type: "rangeRow", range: { row_focus: 3, column_focus: 0 } },
    });
    selectEveryOther(ROWS / 2);
    change((ctx) => {
      ctx.scrollTop = 20000;
    });
    // rows 1 and 3 lie at the top of the window
    expect(tops(CELLS)).toEqual(expect.arrayContaining([20000, 20040]));
  });

  it("a few are all drawn", () => {
    const { selectEveryOther, tops } = mount();
    selectEveryOther(150);
    expect(tops(CELLS)).toHaveLength(150);
  });
});
