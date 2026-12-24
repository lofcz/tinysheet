import { act, fireEvent, render, waitFor } from "@testing-library/react";
import React, { useState } from "react";
import {
  Dialog,
  DialogShell,
  NumberInput,
  SidePane,
  Workbook,
  registerRibbonCommand,
} from "../src";
import type { WorkbookInstance } from "../src";
import {
  Button,
  ColorPicker,
  Combo,
  ContextMenuPopup,
  DropdownMenu,
  Gallery,
  Select,
  SwatchRow,
} from "../src/components/ui";

if (!window.PointerEvent) {
  class PointerEventStub extends MouseEvent {}
  (window as any).PointerEvent = PointerEventStub;
}

const num = (r: number, c: number, v: number) => ({
  r,
  c,
  v: { v, m: String(v), ct: { fa: "General", t: "n" } },
});

const workbook = (sheet: Record<string, any> = {}, props = {}) => {
  const ref = React.createRef<WorkbookInstance>();
  const utils = render(
    <Workbook
      ref={ref}
      lang="en"
      data={[
        {
          name: "Sheet1",
          celldata: [num(0, 0, 1), num(1, 0, 2), num(2, 0, 4)],
          ...sheet,
        },
      ]}
      {...props}
    />
  );
  const { container } = utils;
  return {
    ...utils,
    ref,
    one: <E extends HTMLElement = HTMLElement>(selector: string) =>
      container.querySelector<E>(selector)!,
    ratio: () =>
      container.querySelector(".fortune-zoom-ratio-current")!.textContent,
    grid: () => container.querySelector<HTMLElement>(".luckysheet-cell-input")!,
  };
};

const field = (value: number | null, onChange: (v: number) => void) => (
  <NumberInput aria-label="n" value={value} onChange={onChange} />
);

describe("number input", () => {
  it.each(["onConfirm", "primary button"])(
    "Enter confirms a dialog with the typed value (%s)",
    (way) => {
      const confirmed = jest.fn();
      const Harness = () => {
        const [v, setV] = useState(1);
        const ok = () => confirmed(v);
        return (
          <DialogShell
            title="Series"
            onConfirm={way === "onConfirm" ? ok : undefined}
            footer={
              <Button variant="primary" onClick={ok}>
                OK
              </Button>
            }
          >
            {field(v, setV)}
          </DialogShell>
        );
      };
      const { getByRole } = render(<Harness />);
      const input = getByRole("spinbutton");
      fireEvent.change(input, { target: { value: "5" } });
      fireEvent.keyDown(input, { key: "Enter" });
      expect(confirmed.mock.calls).toEqual([[5]]);
    }
  );

  it("steps from a typed decimal comma", () => {
    const onChange = jest.fn();
    const { getByRole } = render(
      <NumberInput aria-label="n" value={3} step={0.5} onChange={onChange} />
    );
    const input = getByRole("spinbutton");
    fireEvent.change(input, { target: { value: "12,5" } });
    fireEvent.keyDown(input, { key: "ArrowUp" });
    expect(onChange).toHaveBeenLastCalledWith(13);
    fireEvent.change(input, { target: { value: "x" } });
    fireEvent.keyDown(input, { key: "ArrowUp" });
    expect(onChange).toHaveBeenLastCalledWith(3.5);
  });

  it("takes the typed value before a press elsewhere removes the field", () => {
    const onChange = jest.fn();
    const Harness = () => {
      const [shown, setShown] = useState(true);
      return (
        <div>
          <p onMouseDown={() => setShown(false)}>elsewhere</p>
          {shown && field(1, onChange)}
        </div>
      );
    };
    const { getByRole, getByText } = render(<Harness />);
    fireEvent.change(getByRole("spinbutton"), { target: { value: "200" } });
    fireEvent.pointerDown(getByRole("spinbutton"));
    expect(onChange).not.toHaveBeenCalled();
    fireEvent.pointerDown(getByText("elsewhere"));
    fireEvent.mouseDown(getByText("elsewhere"));
    expect(onChange.mock.calls).toEqual([[200]]);
  });

  it("leaves the keys of a composition to the input method", () => {
    const onChange = jest.fn();
    const { getByRole } = render(field(1, onChange));
    const input = getByRole("spinbutton");
    fireEvent.change(input, { target: { value: "2" } });
    fireEvent.keyDown(input, { key: "Enter", isComposing: true });
    fireEvent.keyDown(input, { key: "Enter", keyCode: 229 });
    expect(onChange).not.toHaveBeenCalled();
  });
});

describe("combo", () => {
  const combo = (onCommit: (v: string) => void, onDone = () => {}) => (
    <Combo
      aria-label="Font Size"
      value="11"
      options={[{ value: "11", label: "11" }]}
      onCommit={onCommit}
      onDone={onDone}
    />
  );

  it("applies a typed value that equals the shown one", () => {
    const onCommit = jest.fn();
    const { getByRole } = render(combo(onCommit));
    const input = getByRole("combobox");
    fireEvent.change(input, { target: { value: "1" } });
    fireEvent.change(input, { target: { value: "11" } });
    fireEvent.keyDown(input, { key: "Enter" });
    expect(onCommit).toHaveBeenCalledWith("11");
  });

  it("does not commit while a composition is open", () => {
    const onCommit = jest.fn();
    const onDone = jest.fn();
    const { getByRole } = render(combo(onCommit, onDone));
    const input = getByRole("combobox");
    fireEvent.change(input, { target: { value: "メイ" } });
    fireEvent.keyDown(input, { key: "Enter", isComposing: true });
    fireEvent.keyDown(input, { key: "Escape", isComposing: true });
    expect(onCommit).not.toHaveBeenCalled();
    expect(onDone).not.toHaveBeenCalled();
  });
});

describe("gallery", () => {
  const items = [
    { id: "a", label: "A", preview: "a" },
    { id: "b", label: "B", preview: "b" },
  ];

  it("ends its preview when it closes under the pointer", () => {
    const onPreview = jest.fn();
    const { getByLabelText, unmount } = render(
      <Gallery items={items} onPick={() => {}} onPreview={onPreview} />
    );
    fireEvent.mouseEnter(getByLabelText("A"));
    expect(onPreview).toHaveBeenLastCalledWith("a");
    unmount();
    expect(onPreview).toHaveBeenLastCalledWith(null);
  });

  it("ArrowUp on the first command returns to the tiles", () => {
    const { getByLabelText, getByRole } = render(
      <Gallery
        items={items}
        onPick={() => {}}
        footer={[{ id: "clear", label: "Clear" }]}
      />
    );
    act(() => getByLabelText("A").focus());
    fireEvent.keyDown(getByLabelText("A"), { key: "ArrowDown" });
    expect(document.activeElement).toBe(getByRole("menuitem"));
    fireEvent.keyDown(getByRole("menuitem"), { key: "ArrowUp" });
    expect(document.activeElement).toBe(getByLabelText("B"));
  });
});

describe("colour picker keyboard", () => {
  it("arrows run from Automatic over every row to More Colors", () => {
    const { getByText, getByLabelText } = render(
      <ColorPicker automaticLabel="Automatic" onChange={() => {}} />
    );
    const press = (key: string) =>
      fireEvent.keyDown(document.activeElement!, { key });
    const automatic = getByText("Automatic").closest("button")!;
    const more = getByText("More Colors…").closest("button")!;
    act(() => automatic.focus());
    press("ArrowDown");
    expect(document.activeElement).toBe(getByLabelText("White, Background 1"));
    for (let i = 0; i < 6; i += 1) press("ArrowDown");
    expect(document.activeElement).toBe(getByLabelText("Dark Red"));
    press("ArrowDown");
    expect(document.activeElement).toBe(more);
    press("ArrowUp");
    expect(document.activeElement).toBe(getByLabelText("Dark Red"));
    for (let i = 0; i < 7; i += 1) press("ArrowUp");
    expect(document.activeElement).toBe(automatic);
  });

  it("Cancel in the custom colour gives the keyboard back to the picker", () => {
    const { getByText } = render(<ColorPicker onChange={() => {}} />);
    fireEvent.click(getByText("More Colors…"));
    const cancel = getByText("Cancel").closest("button")!;
    act(() => cancel.focus());
    fireEvent.click(cancel);
    expect(document.activeElement).toBe(
      getByText("More Colors…").closest("button")
    );
  });
});

describe("menus", () => {
  const Menu = () => {
    const ref = React.useRef<HTMLButtonElement>(null);
    return (
      <div className="fortune-container">
        <button type="button" ref={ref}>
          anchor
        </button>
        <DropdownMenu
          open
          onOpenChange={() => {}}
          anchorRef={ref}
          items={[
            {
              id: "colour",
              label: "Colour",
              children: [
                {
                  type: "custom",
                  id: "hex",
                  render: () => <input aria-label="hex" />,
                },
              ],
            },
          ]}
        />
      </div>
    );
  };

  it("Escape in a field of a submenu closes the submenu", () => {
    const { getByRole, getByLabelText, queryByLabelText } = render(<Menu />);
    const item = getByRole("menuitem");
    fireEvent.keyDown(item, { key: "ArrowRight" });
    fireEvent.keyDown(getByLabelText("hex"), { key: "Escape" });
    expect(queryByLabelText("hex")).toBeNull();
    expect(document.activeElement).toBe(item);
  });

  it("Tab does not leave an open context menu", () => {
    const { getByRole } = render(
      <ContextMenuPopup
        x={0}
        y={0}
        items={[{ id: "cut", label: "Cut" }]}
        onClose={() => {}}
      />
    );
    expect(fireEvent.keyDown(getByRole("menuitem"), { key: "Tab" })).toBe(
      false
    );
  });
});

describe("swatch row", () => {
  const row = (value: string, onChange = () => {}, disabled = false) => (
    <SwatchRow
      aria-label="Fill"
      customLabel="Custom"
      value={value}
      onChange={onChange}
      disabled={disabled}
    />
  );

  it("a colour of the workbook loads no image", () => {
    const { container } = render(row("url(https://example.org/x.png)"));
    expect(container.innerHTML).not.toContain("url(");
  });

  it("reports the colour chosen in the browser's dialog once", () => {
    const onChange = jest.fn();
    const { getByLabelText } = render(row("#123456", onChange));
    const input = getByLabelText("Custom") as HTMLInputElement;
    expect(input.value).toBe("#123456");
    ["#111111", "#222222"].forEach((v) =>
      fireEvent.input(input, { target: { value: v } })
    );
    expect(onChange).not.toHaveBeenCalled();
    input.dispatchEvent(new Event("change", { bubbles: true }));
    expect(onChange.mock.calls).toEqual([["#222222"]]);
  });

  it("disabled chips cannot be pressed", () => {
    const { getByLabelText } = render(row("#FFFFFF", () => {}, true));
    expect((getByLabelText("#000000") as HTMLButtonElement).disabled).toBe(
      true
    );
  });
});

describe("focus after a pick", () => {
  const select = (
    <Select
      aria-label="Dash"
      value="a"
      options={[
        { value: "a", label: "Solid" },
        { value: "b", label: "Dots" },
      ]}
      onChange={() => {}}
    />
  );
  const Show: React.FC<{ kind: "dialog" | "pane" }> = ({ kind }) => {
    const [open, setOpen] = useState(false);
    return (
      <>
        <button type="button" onClick={() => setOpen(true)}>
          show
        </button>
        {kind === "dialog" ? (
          <Dialog open={open} title="Move">
            <input aria-label="first" />
            {select}
          </Dialog>
        ) : (
          <SidePane id="p" title="Format" open={open}>
            {select}
          </SidePane>
        )}
      </>
    );
  };

  it.each(["dialog", "pane"] as const)("stays in a %s", (kind) => {
    const off = registerRibbonCommand("test-show", () => <Show kind={kind} />);
    try {
      const { getByText, getByLabelText, getByRole } = workbook(
        {},
        {
          ribbon: [{ id: "t", groups: [{ id: "g", items: ["test-show"] }] }],
        }
      );
      fireEvent.click(getByText("show"));
      const trigger = getByLabelText("Dash: Solid");
      act(() => trigger.focus());
      fireEvent.click(trigger);
      fireEvent.click(getByRole("menuitemradio", { name: "Dots" }));
      expect(document.activeElement).toBe(trigger);
    } finally {
      off();
    }
  });
});

describe("zoom control", () => {
  it("Zoom to Selection is no undo step", () => {
    const { ref, ratio, one, getByText } = workbook();
    act(() => ref.current!.setCellValue(0, 0, "x"));
    fireEvent.click(one(".fortune-zoom-ratio-current"));
    fireEvent.click(getByText("Zoom to Selection"));
    expect(ratio()).not.toBe("100%");
    act(() => ref.current!.handleUndo());
    expect(ref.current!.getCellValue(0, 0)).toBe(1);
  });

  const layout = (track: HTMLElement) => {
    track.getBoundingClientRect = () =>
      ({
        left: 0,
        right: 100,
        width: 100,
        top: 0,
        bottom: 4,
        height: 4,
      }) as any;
  };

  it("the mouse zooms without taking the keyboard from the grid", () => {
    const { one, grid, getByLabelText } = workbook();
    act(() => grid().focus());
    layout(one(".fortune-zoom-slider-track"));
    const slider = one(".fortune-zoom-slider");
    fireEvent.pointerDown(slider, { button: 0, clientX: 90 });
    expect(document.activeElement).toBe(grid());
    // not prevented, a mouse press focuses the control
    [
      slider,
      getByLabelText("Zoom in"),
      getByLabelText("Zoom out"),
      ...Array.from(
        document.querySelectorAll<HTMLElement>(".fortune-view-button")
      ),
    ].forEach((el) => expect(fireEvent.mouseDown(el)).toBe(false));
  });

  it("a press on the thumb changes nothing until it moves", async () => {
    const { one, ratio } = workbook();
    layout(one(".fortune-zoom-slider-track"));
    const slider = one(".fortune-zoom-slider");
    const at = (type: "pointerDown" | "pointerMove", clientX: number) =>
      fireEvent[type](slider, { button: 0, clientX });
    at("pointerDown", 80);
    await waitFor(() => expect(ratio()).toBe("280%"));
    fireEvent.pointerUp(slider);
    at("pointerDown", 84);
    await act(() => new Promise((r) => setTimeout(r, 60)));
    expect(ratio()).toBe("280%");
    at("pointerMove", 94);
    await waitFor(() => expect(ratio()).toBe("340%"));
  });
});

describe("status bar", () => {
  const sum = '.fortune-status-bar-item[data-stat="sum"]';

  it("Esc closes its menu and the grid has the keyboard again", () => {
    const { one, grid } = workbook();
    fireEvent.contextMenu(one(".fortune-status-bar"));
    const item = one(".fortune-status-bar-menu-item");
    expect(document.activeElement).toBe(item);
    fireEvent.keyDown(item, { key: "Escape" });
    expect(one(".fortune-status-bar-menu")).toBeNull();
    expect(document.activeElement).toBe(grid());
  });

  it("a press that others keep to themselves closes its menu too", () => {
    const { one } = workbook();
    fireEvent.contextMenu(one(".fortune-status-bar"));
    const bar = one(".fortune-grid-pane");
    bar.addEventListener("mousedown", (e) => e.stopPropagation());
    fireEvent.mouseDown(bar);
    expect(one(".fortune-status-bar-menu")).toBeNull();
  });

  it("aggregates what is visible, again after rows are hidden", async () => {
    const { ref, one } = workbook();
    act(() => ref.current!.setSelection([{ row: [0, 2], column: [0, 0] }]));
    await waitFor(() => expect(one(sum).textContent).toBe("Sum: 7"));
    act(() => ref.current!.hideRowOrColumn(["1"], "row"));
    act(() => ref.current!.setSelection([{ row: [0, 2], column: [0, 0] }]));
    await waitFor(() => expect(one(sum).textContent).toBe("Sum: 5"));
  });
});

describe("split panes", () => {
  const split = () => ({
    frozen: {
      type: "rangeRow",
      split: true,
      top: 0,
      range: { row_focus: 4, column_focus: 0 },
    },
  });
  const wheel = (area: HTMLElement, init: WheelEventInit) =>
    act(() => {
      area.dispatchEvent(
        new WheelEvent("wheel", {
          bubbles: true,
          cancelable: true,
          clientX: 20,
          clientY: 20,
          ...init,
        })
      );
    });

  it("Ctrl+wheel over a pane zooms the sheet", () => {
    const { one, ratio } = workbook(split());
    wheel(one(".fortune-cell-area"), { deltaY: -100, ctrlKey: true });
    expect(ratio()).toBe("110%");
  });

  it("small deltas of a trackpad add up", () => {
    const { one, ref } = workbook(split());
    const top = () => (ref.current!.getSheet() as any).frozen.top ?? 0;
    const area = one(".fortune-cell-area");
    for (let i = 0; i < 5; i += 1) wheel(area, { deltaY: 2 });
    expect(top()).toBe(0);
    for (let i = 0; i < 20; i += 1) wheel(area, { deltaY: 2 });
    expect(top()).toBeGreaterThan(0);
    expect(top()).toBeLessThan(4);
  });

  it("the bars stay put in a workbook that can only be read", () => {
    const { one, ref } = workbook(split(), { allowEdit: false });
    const before = (ref.current!.getSheet() as any).frozen;
    const bar = one(".fortune-split-bar-h");
    fireEvent.mouseDown(bar, { button: 0, clientY: 100 });
    fireEvent.mouseMove(bar, { clientY: 1 });
    fireEvent.mouseUp(bar, { clientY: 1 });
    expect((ref.current!.getSheet() as any).frozen).toEqual(before);
  });
});

describe("toolbar items of a host", () => {
  it("give the keyboard back to the grid", () => {
    const { one, grid } = workbook({}, { toolbarItems: ["sort-cell"] });
    const button = one<HTMLElement>(".fortune-ribbon .fortune-toolbar-button");
    expect(button).toBeTruthy();
    act(() => button.focus());
    fireEvent.click(button);
    expect(document.activeElement).toBe(grid());
  });
});
