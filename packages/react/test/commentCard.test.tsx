import { act, fireEvent, render, waitFor } from "@testing-library/react";
import React from "react";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";

const ann = { id: "ann", name: "Ann" };
const post = (id: string, text: string) => ({
  id,
  author: ann,
  created: new Date().toISOString(),
  text,
});

function mount(sheet: any = {}) {
  const ref = React.createRef<WorkbookInstance>();
  const onCommentChange = jest.fn();
  const { container } = render(
    <Workbook
      ref={ref}
      lang="en"
      currentUser={ann}
      hooks={{ onCommentChange }}
      data={[
        {
          name: "Sheet1",
          id: "s1",
          row: 40,
          column: 8,
          defaultRowHeight: 19,
          defaultColWidth: 73,
          celldata: [],
          threadedComments: [
            {
              ...post("t1", "First"),
              r: 1,
              c: 1,
              replies: [post("r1", "Reply")],
            },
          ],
          ...sheet,
        },
      ]}
    />
  );
  const one = (s: string) => container.querySelector(s) as HTMLElement;
  const open = async () => {
    act(() => {
      ref.current!.setSelection([{ row: [1, 1], column: [1, 1] }]);
    });
    act(() => {
      ref.current!.setContext(
        (ctx) => {
          ctx.threadedCommentCard = { sheetId: "s1", r: 1, c: 1, mode: "view" };
        },
        { noHistory: true }
      );
    });
    await waitFor(() => expect(one(".fortune-thread-card")).toBeTruthy());
  };
  const link = (id: string, n: number) =>
    one(`[data-post-id="${id}"]`).querySelectorAll<HTMLElement>(
      ".fortune-thread-link"
    )[n];
  const press = (el: HTMLElement) => {
    el.focus();
    fireEvent.click(el);
  };
  return { ref, one, open, link, press, onCommentChange };
}

describe("the keyboard after an action of the card", () => {
  it("is back in the grid once the thread is deleted", async () => {
    const view = mount();
    await view.open();
    view.press(view.one('[aria-label="Delete thread"]'));
    await waitFor(() => expect(view.one(".fortune-thread-card")).toBeNull());
    expect(document.activeElement).toBe(view.one(".luckysheet-cell-input"));
  });

  it("stays in the card after editing or deleting a reply", async () => {
    const view = mount();
    await view.open();
    const inCard = () =>
      view.one(".fortune-thread-card").contains(document.activeElement);
    view.press(view.link("r1", 0));
    const box = view.one(".fortune-thread-edit textarea");
    fireEvent.keyDown(box, { key: "Escape" });
    expect(view.one(".fortune-thread-edit")).toBeNull();
    expect(inCard()).toBe(true);
    view.press(view.link("r1", 1));
    await waitFor(() => expect(view.one('[data-post-id="r1"]')).toBeNull());
    expect(inCard()).toBe(true);
  });
});

it("reports no change that the sheet's protection refused", async () => {
  const view = mount({ config: { authority: { sheet: 1 } } });
  await view.open();
  const box = view.one(".fortune-thread-reply textarea");
  fireEvent.change(box, { target: { value: "More" } });
  fireEvent.keyDown(box, { key: "Enter", ctrlKey: true });
  view.press(view.link("r1", 1));
  fireEvent.click(view.one('[aria-label="Resolve thread"]'));
  view.press(view.one('[aria-label="Delete thread"]'));
  await act(async () => {});
  expect(
    view.ref.current!.getSheet().threadedComments![0].replies
  ).toHaveLength(1);
  expect(view.onCommentChange).not.toHaveBeenCalled();
});

describe("the hover preview", () => {
  const at = (r: number, c: number) => ({
    clientX: c * 74 + 5,
    clientY: r * 20 + 5,
  });
  const preview = (view: ReturnType<typeof mount>) =>
    view.one(".fortune-thread-card-preview");
  const later = (ms: number) =>
    act(() => {
      jest.advanceTimersByTime(ms);
    });
  const start = () => {
    const view = mount();
    const area = view.one(".fortune-cell-area");
    area.getBoundingClientRect = () => ({ left: 0, top: 0 }) as DOMRect;
    jest.useFakeTimers();
    return { view, area };
  };
  afterEach(() => jest.useRealTimers());

  it("does not open for a cell the pointer only passed", () => {
    const { view, area } = start();
    fireEvent.mouseMove(area, at(1, 1));
    later(50);
    fireEvent.mouseMove(area, at(5, 5));
    later(1000);
    expect(preview(view)).toBeNull();
    fireEvent.mouseMove(area, at(1, 1));
    later(50);
    fireEvent.mouseLeave(area);
    later(1000);
    expect(preview(view)).toBeNull();
  });

  it("stays open when the pointer comes straight back", () => {
    const { view, area } = start();
    fireEvent.mouseMove(area, at(1, 1));
    later(300);
    expect(preview(view)).toBeTruthy();
    fireEvent.mouseMove(area, at(5, 5));
    later(50);
    fireEvent.mouseMove(area, at(1, 1));
    later(1000);
    expect(preview(view)).toBeTruthy();
  });
});
