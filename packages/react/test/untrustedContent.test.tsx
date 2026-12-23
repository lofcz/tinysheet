import { act, fireEvent, render, waitFor } from "@testing-library/react";
import React from "react";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";

const IMG = '<img src="x" onerror="window.__ran=1">';

function mount(cell: any, extra: any = {}) {
  const ref = React.createRef<WorkbookInstance>();
  const result = render(
    <Workbook
      ref={ref}
      lang="en"
      data={[
        {
          name: "Sheet1",
          id: "s1",
          order: 0,
          row: 10,
          column: 5,
          celldata: [{ r: 0, c: 0, v: cell }],
          ...extra,
        },
      ]}
    />
  );
  const one = (selector: string) =>
    result.container.querySelector(selector) as HTMLDivElement;
  return {
    ...result,
    ref,
    select: () =>
      act(() => {
        ref.current!.setSelection([{ row: [0, 0], column: [0, 0] }]);
      }),
    edit: async () => {
      fireEvent.keyDown(one(".fortune-container"), { key: "F2", keyCode: 113 });
    },
    bar: () => one("#luckysheet-functionbox-cell"),
    editor: () => one("#luckysheet-rich-text-editor"),
  };
}

const plain = (v: string) => ({ v, m: v, ct: { fa: "General", t: "g" } });

describe("cell text in the editors", () => {
  it.each([
    ["starting with a span", `<span>${IMG}</span>`],
    ["with markup", `a ${IMG}`],
    ["with character references", "a &lt; b &amp; c&copy=1"],
    ["with a script tag", "<script>1</script>"],
  ])("%s is shown as typed", async (_name, text) => {
    const view = mount(plain(text));
    view.select();
    expect(view.bar().textContent).toBe(text);
    await view.edit();
    await waitFor(() => expect(view.editor().textContent).toBe(text));
    expect(view.container.querySelector("img[src=x]")).toBeNull();
  });

  it("a formula is shown as typed", async () => {
    const f = `="${IMG.replace(/"/g, "'")}"&A2`;
    const view = mount({ f, v: "", m: "" });
    view.select();
    expect(view.bar().textContent).toBe(f);
    await view.edit();
    await waitFor(() => expect(view.editor().textContent).toBe(f));
    expect(view.container.querySelector("img[src=x]")).toBeNull();
  });

  it("a formula stored without its equals sign is text", async () => {
    const view = mount({ f: IMG, v: "", m: "" });
    view.select();
    await view.edit();
    await waitFor(() => expect(view.editor().textContent).toBe(IMG));
    expect(view.container.querySelector("img[src=x]")).toBeNull();
  });

  it("rich text runs are text with styles", async () => {
    const view = mount({
      ct: {
        fa: "General",
        t: "inlineStr",
        s: [
          { v: `1 < 2 ${IMG}`, bl: 1 },
          { v: "&amp;", fc: `red'>${IMG}` },
        ],
      },
    });
    view.select();
    await view.edit();
    await waitFor(() =>
      expect(view.editor().textContent).toBe(`1 < 2 ${IMG}&amp;`)
    );
    expect(view.editor().querySelectorAll("span")).toHaveLength(2);
    expect(view.editor().querySelector("span")!.style.fontWeight).toBe("bold");
    expect(view.container.querySelector("img[src=x]")).toBeNull();
  });
});

describe("notes", () => {
  const note = (value: string) => ({
    ...plain("x"),
    ps: {
      left: null,
      top: null,
      width: null,
      height: null,
      value,
      isShow: true,
    },
  });

  it("a note is plain text", async () => {
    const text = `5 < 6 ${IMG}\nsecond line`;
    const view = mount(note(text));
    await waitFor(() =>
      expect(
        view.container.querySelector("#comment-editor-0_0")!.textContent
      ).toBe(text)
    );
    expect(view.container.querySelector("img[src=x]")).toBeNull();
  });

  it("a note saved as editor markup keeps its lines", async () => {
    const view = mount(note("one<br>two &amp; three<div>four</div>"));
    await waitFor(() =>
      expect(
        view.container.querySelector("#comment-editor-0_0")!.textContent
      ).toBe("one\ntwo & three\nfour")
    );
  });
});

describe("pasted HTML", () => {
  it("is only parsed in an inert document", async () => {
    const view = mount(plain("x"));
    view.select();
    act(() => view.editor().focus());
    const html = `<table><tr><td>${IMG}</td></tr></table>`;
    const live: string[] = [];
    const proto = Object.getOwnPropertyDescriptor(
      Element.prototype,
      "innerHTML"
    )!;
    Object.defineProperty(Element.prototype, "innerHTML", {
      ...proto,
      set(this: Element, v: string) {
        if (this.ownerDocument === document) live.push(v);
        proto.set!.call(this, v);
      },
    });
    try {
      const e = new Event("paste") as any;
      e.clipboardData = {
        getData: (t: string) => (t === "text/html" ? html : ""),
        files: [],
      };
      act(() => {
        document.dispatchEvent(e);
      });
    } finally {
      Object.defineProperty(Element.prototype, "innerHTML", proto);
    }
    expect(live.filter((v) => v.includes("onerror"))).toEqual([]);
  });
});
