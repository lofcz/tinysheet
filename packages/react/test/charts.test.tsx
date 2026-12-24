import { act, fireEvent, render, waitFor } from "@testing-library/react";
import React from "react";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";

const cell = (r: number, c: number, v: number | string) => ({
  r,
  c,
  v:
    typeof v === "number"
      ? { v, m: String(v), ct: { fa: "General", t: "n" } }
      : { v, m: v, ct: { fa: "General", t: "g" } },
});

const celldata = [
  cell(0, 1, "Sales"),
  cell(0, 2, "Share"),
  cell(1, 0, "Jan"),
  cell(1, 1, 10),
  cell(1, 2, 0.2),
  cell(2, 0, "Feb"),
  cell(2, 1, 20),
  cell(2, 2, 0.3),
  cell(3, 0, "Mar"),
  cell(3, 1, 30),
  cell(3, 2, 0.5),
];

function renderBook() {
  const ref = React.createRef<WorkbookInstance>();
  const utils = render(
    <Workbook
      ref={ref}
      lang="en"
      data={[
        {
          name: "Sheet1",
          celldata,
          charts: [
            {
              id: "c1",
              type: "column",
              grouping: "clustered",
              series: [1, 2].map((c) => ({
                nameRef: { sheetId: "s1", row: [0, 0], column: [c, c] },
                values: { sheetId: "s1", row: [1, 3], column: [c, c] },
                categories: { sheetId: "s1", row: [1, 3], column: [0, 0] },
              })),
              left: 300,
              top: 40,
              width: 320,
              height: 200,
            },
          ],
          id: "s1",
        } as any,
      ]}
    />
  );
  return { ...utils, ref };
}

const chartOf = (ref: React.RefObject<WorkbookInstance>) =>
  (ref.current!.getSheet() as any).charts[0];

describe("chart UI, round 2", () => {
  it("anchors charts from older files to their cells", async () => {
    const { ref } = renderBook();
    await waitFor(() => expect(chartOf(ref).anchor).toBeTruthy());
    expect(chartOf(ref).anchor.from.col).toBe(4);
  });

  it("right-click opens the chart menu with picture export entries", async () => {
    const { container } = renderBook();
    const box = await waitFor(() => {
      const el = container.querySelector(".fortune-chart-box");
      expect(el).toBeTruthy();
      return el as HTMLElement;
    });
    fireEvent.contextMenu(box, { clientX: 20, clientY: 30 });
    const menu = container.querySelector(".fortune-chart-menu") as HTMLElement;
    expect(menu).toBeTruthy();
    const keys = Array.from(menu.querySelectorAll("[data-key]")).map((el) =>
      el.getAttribute("data-key")
    );
    expect(keys).toEqual([
      "cut",
      "copy",
      "copyAsImage",
      "exportPng",
      "exportSvg",
      "resetStyle",
      "changeType",
      "selectData",
      "moveChart",
      "bringToFront",
      "sendToBack",
      "edit",
      "delete",
    ]);
    // Excel's wording: "Format Chart Area…"
    expect(menu.querySelector('[data-key="edit"]')!.textContent).toContain(
      "Format Chart Area"
    );
    fireEvent.click(menu.querySelector('[data-key="edit"]')!);
    expect(container.querySelector(".fortune-chart-menu")).toBeNull();
    expect(container.querySelector(".fortune-chart-editor")).toBeTruthy();
  });

  it("the editor switches to a combo with a secondary axis, styles and palettes", async () => {
    const { container, ref } = renderBook();
    const box = await waitFor(() => {
      const el = container.querySelector(".fortune-chart-box");
      expect(el).toBeTruthy();
      return el as HTMLElement;
    });
    fireEvent.doubleClick(box);
    const editor = container.querySelector(
      ".fortune-chart-editor"
    ) as HTMLElement;
    const typeSelect = editor.querySelector("select") as HTMLSelectElement;
    fireEvent.change(typeSelect, {
      target: { value: "comboColumnLineSecondary" },
    });
    let chart = chartOf(ref);
    expect(chart.type).toBe("combo");
    expect(chart.series.map((s: any) => s.type)).toEqual(["column", "line"]);
    expect(chart.series[1].secondary).toBe(true);

    // style gallery: 8 live thumbnails
    const tiles = editor.querySelectorAll(".fortune-chart-style-tile");
    expect(tiles).toHaveLength(8);
    fireEvent.click(tiles[1]);
    chart = chartOf(ref);
    expect(chart.style).toBe(2);
    expect(chart.dataLabels).toBe(true);

    fireEvent.click(
      editor.querySelectorAll(".fortune-chart-palette")[4] as HTMLElement
    );
    expect(chartOf(ref).palette).toBe("monochrome1");

    // placement
    const radios = editor.querySelectorAll('input[type="radio"]');
    fireEvent.click(radios[2]);
    expect(chartOf(ref).placement).toBe("absolute");
  });

  it("trendlines and error bars are set per series", async () => {
    const { container, ref } = renderBook();
    const box = await waitFor(() => {
      const el = container.querySelector(".fortune-chart-box");
      expect(el).toBeTruthy();
      return el as HTMLElement;
    });
    fireEvent.doubleClick(box);
    const analysis = container.querySelector(
      ".fortune-chart-series-analysis"
    ) as HTMLElement;
    const [trend] = Array.from(analysis.querySelectorAll("select"));
    fireEvent.change(trend, { target: { value: "polynomial" } });
    expect(chartOf(ref).series[0].trendlines).toEqual([{ type: "polynomial" }]);
    const selects = container
      .querySelector(".fortune-chart-series-analysis")!
      .querySelectorAll("select");
    fireEvent.change(selects[selects.length - 1], {
      target: { value: "percentage" },
    });
    expect(chartOf(ref).series[0].errorBars).toEqual({ type: "percentage" });
    // the chart renders the trendline (dotted path)
    await waitFor(() =>
      expect(
        container.querySelector('.fortune-chart-svg [stroke-dasharray="2 3"]')
      ).toBeTruthy()
    );
  });

  it("a selected chart shows the Chart Design and Format tabs", async () => {
    const { container } = renderBook();
    const box = await waitFor(() => {
      const el = container.querySelector(".fortune-chart-box");
      expect(el).toBeTruthy();
      return el as HTMLElement;
    });
    const tabs = () =>
      Array.from(container.querySelectorAll(".fortune-ribbon [role=tab]")).map(
        (el) => el.getAttribute("data-tab")
      );
    expect(tabs()).not.toContain("chartDesign");
    fireEvent.mouseDown(box, { button: 0 });
    fireEvent.mouseUp(window, { button: 0 });
    await waitFor(() =>
      expect(tabs().slice(-2)).toEqual(["chartDesign", "chartFormat"])
    );
    const design = container.querySelector(
      '.fortune-ribbon [role=tab][data-tab="chartDesign"]'
    ) as HTMLElement;
    expect(design.getAttribute("data-context")).toBe("chartTools");
    fireEvent.click(design);
    await waitFor(() =>
      expect(
        container.querySelector('[data-ribbon-group="chartLayouts"]')
      ).toBeTruthy()
    );
    fireEvent.keyDown(
      container.querySelector(".fortune-chart-box[role=figure]") as HTMLElement,
      { key: "Escape", code: "Escape" }
    );
    await waitFor(() => expect(tabs()).not.toContain("chartDesign"));
    // back to the tab shown before
    expect(
      container
        .querySelector('.fortune-ribbon [role=tab][aria-selected="true"]')
        ?.getAttribute("data-tab")
    ).toBe("home");
  });

  it("hidden rows collapse a move-and-size chart", async () => {
    const { container, ref } = renderBook();
    await waitFor(() => expect(chartOf(ref).anchor).toBeTruthy());
    const { from, to } = chartOf(ref).anchor;
    act(() => {
      ref.current!.hideRowOrColumn(
        Array.from({ length: to.row - from.row + 1 }, (_, i) =>
          String(from.row + i)
        ),
        "row"
      );
    });
    await waitFor(() =>
      expect(container.querySelector(".fortune-chart-box")).toBeNull()
    );
  });

  const open = async () => {
    const book = renderBook();
    const box = await waitFor(() => {
      const el = book.container.querySelector(".fortune-chart-box");
      expect(el).toBeTruthy();
      return el as HTMLElement;
    });
    fireEvent.doubleClick(box);
    return book;
  };
  const pickElement = (container: HTMLElement, label: string) => {
    const box = container.querySelector(
      ".fortune-chart-editor-element [role=combobox], .fortune-chart-editor-element button"
    ) as HTMLElement;
    fireEvent.click(box);
    const option = Array.from(
      document.querySelectorAll("[role=menuitemradio]")
    ).find((el) => el.textContent?.includes(label)) as HTMLElement;
    expect(option).toBeTruthy();
    fireEvent.click(option);
  };
  const field = (container: HTMLElement, label: string) => {
    const found = Array.from(
      container.querySelectorAll(".fortune-chart-editor label")
    ).find((l) => l.textContent?.startsWith(label)) as HTMLLabelElement;
    expect(found).toBeTruthy();
    return (found.querySelector("input, select") ??
      document.getElementById(found.htmlFor)) as HTMLInputElement;
  };

  it("the pane has the axis type and its dates", async () => {
    const { container, ref } = await open();
    pickElement(container, "Horizontal (Category) Axis");
    const type = () => field(container, "Axis Type");
    fireEvent.change(type(), { target: { value: "date" } });
    expect(chartOf(ref).categoryAxisOptions).toEqual({ date: { auto: false } });
    const least = field(container, "Minimum");
    expect(least.type).toBe("date");
    fireEvent.change(least, { target: { value: "2024-01-01" } });
    fireEvent.blur(least);
    expect(chartOf(ref).categoryAxisOptions.date.min).toBe(45292);
    fireEvent.change(type(), { target: { value: "text" } });
    expect(chartOf(ref).categoryAxisOptions).toEqual({ text: true });
  });

  it("the pane has the secondary axis of a series", async () => {
    const { container, ref } = await open();
    pickElement(container, "Share");
    fireEvent.click(field(container, "Plot on secondary axis"));
    expect(chartOf(ref).series[1].secondary).toBe(true);
    pickElement(container, "Secondary Vertical (Value) Axis");
    const max = field(container, "Maximum");
    fireEvent.change(max, { target: { value: "2" } });
    fireEvent.blur(max);
    expect(chartOf(ref).secondaryValueAxis).toEqual({ max: 2 });
    expect(chartOf(ref).valueAxis).toBeUndefined();
  });

  it("legend entries are deleted in the pane", async () => {
    const { container, ref } = await open();
    pickElement(container, "Legend");
    fireEvent.click(field(container, "Share"));
    expect(chartOf(ref).series.map((s: any) => !!s.legendHidden)).toEqual([
      false,
      true,
    ]);
  });

  it("Delete takes the selected title away, then the chart", async () => {
    const { container, ref } = await open();
    const title = field(container, "Chart title");
    fireEvent.change(title, { target: { value: "Sales" } });
    fireEvent.blur(title);
    expect(chartOf(ref).title).toBe("Sales");
    pickElement(container, "Chart Title");
    const box = container.querySelector(".fortune-chart-box") as HTMLElement;
    fireEvent.keyDown(box, { key: "Delete" });
    expect(chartOf(ref).title).toBeUndefined();
    fireEvent.keyDown(box, { key: "Delete" });
    expect((ref.current!.getSheet() as any).charts).toEqual([]);
  });
});
