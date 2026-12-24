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

it("a comment being edited keeps its new text until it is saved or cancelled", () => {
  const user = { id: "u", name: "U" };
  const thread = {
    id: "t",
    r: 3,
    c: 3,
    text: "hello",
    author: user,
    created: "2026-01-01T00:00:00Z",
    replies: [],
  };
  const view = mount([{ threadedComments: [thread] }], { currentUser: user });
  view.select([3, 3]);
  const open = () =>
    act(() =>
      view.api().setContext((ctx) => {
        ctx.threadedCommentCard = { sheetId: "s1", r: 3, c: 3, mode: "view" };
      })
    );
  const field = () =>
    view.one(".fortune-thread-edit textarea") as HTMLTextAreaElement;
  open();
  fireEvent.click(view.one(".fortune-thread-link"));
  fireEvent.mouseDown(view.one(BAR));
  open();
  expect(field()).toBeNull();
  fireEvent.click(view.one(".fortune-thread-link"));
  fireEvent.change(field(), { target: { value: "hello there" } });
  fireEvent.mouseDown(view.one(BAR));
  open();
  expect(field().value).toBe("hello there");
  fireEvent.click(view.one(".fortune-thread-edit .fortune-thread-button"));
  fireEvent.mouseDown(view.one(BAR));
  open();
  expect(field()).toBeNull();
});
