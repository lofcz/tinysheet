import { act, fireEvent, render, waitFor } from "@testing-library/react";
import React from "react";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";
import { showRibbonItem } from "./ribbonHelpers";

function mount(settings: any = {}, sheet: any = {}) {
  const ref = React.createRef<WorkbookInstance>();
  const onOp = jest.fn();
  const celldata = Array.from({ length: 120 }, (_, r) => ({
    r,
    c: 0,
    v: { v: r, m: `${r}` },
  }));
  const view = render(
    <Workbook
      ref={ref}
      lang="en"
      onOp={onOp}
      data={[{ name: "Sheet1", id: "s1", celldata, ...sheet }]}
      {...settings}
    />
  );
  const command = (id: string) =>
    fireEvent.click(
      showRibbonItem(view.container, id)!.querySelector("button")!
    );
  const setup = () => ref.current!.getSheet().pageSetup ?? {};
  const field = (id: string) =>
    document.querySelector<HTMLInputElement>(`input[id$="-${id}"]`)!;
  return { ...view, ref, command, setup, field, onOp };
}
const type = (el: HTMLElement, value: string) =>
  fireEvent.change(el, { target: { value } });

describe("Page Setup", () => {
  it("number fields can be emptied and typed anew", async () => {
    const view = mount();
    view.command("page-setup");
    const scale = view.field("scale");
    type(scale, "");
    expect(scale.value).toBe("");
    type(scale, "8");
    type(scale, "85");
    const first = view.field("first");
    type(first, "");
    expect(first.value).toBe("");
    type(first, "5");
    expect(first.value).toBe("5");
    fireEvent.click(view.getByRole("button", { name: "OK" }));
    await waitFor(() =>
      expect(view.setup()).toMatchObject({ scale: 85, firstPageNumber: 5 })
    );
  });

  it("a field left empty shows its value again", () => {
    const view = mount({}, { pageSetup: { scale: 70, firstPageNumber: 3 } });
    view.command("page-setup");
    const scale = view.field("scale");
    type(scale, "");
    fireEvent.blur(scale);
    expect(scale.value).toBe("70");
    const first = view.field("first");
    type(first, "");
    fireEvent.blur(first);
    expect(first.value).toBe("Auto");
    type(first, "-2");
    expect(first.value).toBe("-2");
  });
});

describe("Print Preview", () => {
  const pageNumber = () =>
    document.querySelector<HTMLElement>(".fortune-print-page")?.dataset.page;

  it("goes to the page typed", async () => {
    const view = mount();
    view.command("print");
    const page = await waitFor(() => {
      expect(pageNumber()).toBe("1");
      return view.field("page");
    });
    type(page, "");
    expect(page.value).toBe("");
    type(page, "2");
    await waitFor(() => expect(pageNumber()).toBe("2"));
    type(page, "1.5");
    await waitFor(() => expect(pageNumber()).toBe("1"));
  });
});

describe("a read-only workbook", () => {
  it("prints with other settings without changing the sheet", async () => {
    const view = mount({ allowEdit: false }, { pageSetup: { scale: 90 } });
    view.command("print");
    const select = await waitFor(() => {
      const el = document.querySelector<HTMLSelectElement>(
        '.fortune-pp-settings select[aria-label="Orientation"]'
      );
      expect(el).toBeTruthy();
      return el!;
    });
    type(select, "landscape");
    await waitFor(() => {
      const paper = document.querySelector<HTMLElement>(".fortune-pp-page")!;
      expect(paper.style.width).toBe("1056px");
    });
    expect(select.value).toBe("landscape");
    expect(view.setup()).toEqual({ scale: 90 });
    expect(view.onOp).not.toHaveBeenCalled();
  });

  it("cannot drag page breaks", async () => {
    const view = mount(
      { allowEdit: false },
      { pageSetup: { rowBreaks: [20] } }
    );
    act(() =>
      view.ref.current!.setContext(
        (ctx) => {
          ctx.pageLayout = { breakPreviewSheets: ["s1"] };
        },
        { noHistory: true }
      )
    );
    const line = await waitFor(() => {
      const el = view.container.querySelector(".fortune-page-break.manual");
      expect(el).toBeTruthy();
      return el!;
    });
    expect(view.container.querySelector(".fortune-page-area-edge")).toBeNull();
    fireEvent.mouseDown(line, { button: 0, clientY: 400 });
    expect(
      view.container.querySelector(".fortune-page-break-ghost")
    ).toBeNull();
  });
});

it("lines of page breaks outside the view are not drawn", async () => {
  const view = mount();
  act(() =>
    view.ref.current!.setContext(
      (ctx) => {
        ctx.cellmainHeight = 500;
        ctx.cellmainWidth = 500;
        ctx.pageLayout = { shownBreakSheets: ["s1"] };
      },
      { noHistory: true }
    )
  );
  const lines = () =>
    Array.from(
      view.container.querySelectorAll<HTMLElement>(".fortune-page-break-row")
    ).map((el) => el.dataset.index);
  await waitFor(() =>
    expect(view.container.querySelector(".fortune-page-breaks")).toBeTruthy()
  );
  expect(lines()).toEqual([]);
  fireEvent.scroll(view.container.querySelector(".luckysheet-scrollbar-y")!, {
    target: { scrollTop: 600 },
  });
  await waitFor(() => expect(lines()).toEqual(["45"]));
});
