import { act, fireEvent, render } from "@testing-library/react";
import React from "react";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";

Object.defineProperty(HTMLElement.prototype, "innerText", {
  configurable: true,
  get(this: HTMLElement) {
    return this.textContent;
  },
  set(this: HTMLElement, text: string) {
    this.textContent = text;
  },
});
HTMLElement.prototype.scrollIntoView = () => {};

function mount(sheets: any[], props: any = {}) {
  const ref = React.createRef<WorkbookInstance>();
  const { container } = render(
    <Workbook
      ref={ref}
      lang="en"
      data={sheets.map((sheet, i) => ({
        name: `Sheet${i + 1}`,
        id: `s${i + 1}`,
        order: i,
        status: i === 0 ? 1 : 0,
        row: 30,
        column: 10,
        celldata: [],
        ...sheet,
      }))}
      {...props}
    />
  );
  const one = (s: string) => container.querySelector(s) as HTMLElement;
  const api = () => ref.current!;
  const select = (...cells: [number, number][]) =>
    act(() =>
      api().setSelection(
        cells.map(([r, c]) => ({ row: [r, r], column: [c, c] }))
      )
    );
  const value = (r: number, c: number, id = "s1") => {
    const cell = api().getSheet({ id }).data![r][c];
    return cell?.f ?? cell?.v ?? null;
  };
  return { container, one, api, select, value };
}

const BAR = "#luckysheet-functionbox-cell";

it("a comment that was not posted yet is still there when its card opens again", () => {
  const view = mount([{}]);
  view.select([3, 3]);
  const open = () =>
    act(() =>
      view.api().setContext((ctx) => {
        ctx.threadedCommentCard = { sheetId: "s1", r: 3, c: 3, mode: "new" };
      })
    );
  open();
  fireEvent.change(view.one(".fortune-mention-textarea"), {
    target: { value: "a long draft" },
  });
  fireEvent.mouseDown(view.one(BAR));
  expect(view.one(".fortune-mention-textarea")).toBeNull();
  open();
  expect(
    (view.one(".fortune-mention-textarea") as HTMLTextAreaElement).value
  ).toBe("a long draft");
});
