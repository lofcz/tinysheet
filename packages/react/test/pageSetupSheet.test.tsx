import { act, fireEvent } from "@testing-library/react";
import { registerPageLayoutFeature } from "../src";
import { alertText, book, open, second, type } from "./dialogHelpers";
import { showRibbonItem } from "./ribbonHelpers";

registerPageLayoutFeature();

it("Page Setup changes the sheet it was opened on", async () => {
  const view = open([book(), second]);
  fireEvent.click(view.command("page-setup"));
  fireEvent.click(view.getByLabelText("Landscape"));
  act(() => view.ref.current!.activateSheet({ id: "s2" }));
  view.primary();
  expect(view.sheet("s2").pageSetup).toBeUndefined();
  expect(view.sheet("s1").pageSetup?.orientation).toBe("landscape");
});

it("references to another sheet are refused", () => {
  const view = open([book(), second]);
  fireEvent.click(view.command("page-setup"));
  fireEvent.click(view.getByRole("tab", { name: "Sheet" }));
  const area = view.getByLabelText(/^Print area/);
  type(area, "$A$1,Sheet2!$A$1:$B$5");
  view.primary();
  expect(alertText()).toContain("Sheet2");
  expect(view.sheet().pageSetup).toBeUndefined();
  type(area, "Sheet1!$A$1:$B$5");
  view.primary();
  expect(view.sheet().pageSetup?.printArea).toHaveLength(1);
});

it("margins are never negative", () => {
  const view = open([book()]);
  fireEvent.click(view.command("page-setup"));
  fireEvent.click(view.getByRole("tab", { name: "Margins" }));
  type(view.getByLabelText(/^Left/), "-2");
  view.primary();
  expect(view.sheet().pageSetup?.margins?.left).toBe(0);
});

describe("edges of the print area", () => {
  const edges = (view: ReturnType<typeof open>) => {
    fireEvent.click(view.command("view-page-break"));
    return Array.from(
      view.container.querySelectorAll<HTMLElement>(".fortune-page-area-edge")
    );
  };

  it("a click sets no print area", () => {
    const view = open([book()]);
    const bottom = edges(view)[1];
    const at = {
      button: 0,
      clientX: 5,
      clientY: parseFloat(bottom.style.top) + 2,
    };
    fireEvent.mouseDown(bottom, at);
    fireEvent.mouseUp(window, at);
    expect(view.sheet().pageSetup?.printArea).toBeUndefined();
  });

  it("whole columns stay whole", () => {
    const whole = (a: number, b: number) => ({
      row: [0, 1048575],
      column: [a, b],
    });
    const view = open([
      book({ pageSetup: { printArea: [whole(0, 0), whole(1, 1)] } }),
    ]);
    const right = edges(view)[3];
    const x = parseFloat(right.style.left) + 2;
    fireEvent.mouseDown(right, { button: 0, clientX: x, clientY: 5 });
    fireEvent.mouseMove(window, { clientX: x * 3, clientY: 5 });
    fireEvent.mouseUp(window, { clientX: x * 3, clientY: 5 });
    expect(view.sheet().pageSetup?.printArea).toEqual([
      whole(0, 2),
      whole(1, 1),
    ]);
  });
});

describe("a read-only workbook", () => {
  it.each(["show-gridlines", "show-headings", "sheet-gridlines"])(
    "%s changes the view of this user only",
    (id) => {
      const onOp = jest.fn();
      const view = open([book()], { allowEdit: false, onOp });
      onOp.mockClear();
      const box = showRibbonItem(view.container, id)!.querySelector(
        "input, [role=checkbox]"
      )!;
      fireEvent.click(box);
      const { showGridLines, showRowColHeaders } = view.sheet();
      expect(showGridLines === 0 || showRowColHeaders === false).toBe(true);
      expect(onOp).not.toHaveBeenCalled();
    }
  );
});
