import { act, fireEvent, render, waitFor } from "@testing-library/react";
import React from "react";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";

// rows of 20px and columns of 74px
function mount(picture: any = {}, others: any[] = []) {
  const ref = React.createRef<WorkbookInstance>();
  const image = {
    id: "p",
    src: "data:image/png;base64,AAAA",
    left: 100.4,
    top: 45,
    width: 100,
    height: 30,
    ...picture,
  };
  const { container } = render(
    <Workbook
      ref={ref}
      lang="en"
      data={[
        {
          name: "Sheet1",
          id: "s1",
          order: 0,
          status: 1,
          row: 60,
          column: 20,
          defaultRowHeight: 19,
          defaultColWidth: 73,
          celldata: [],
          images: [image],
        },
        ...others,
      ]}
    />
  );
  const box = (id = "p") => {
    const { left, top, width, height } = container.querySelector<HTMLElement>(
      `[id="${id}"], #luckysheet-modal-dialog-activeImage`
    )!.style;
    return [left, top, width, height];
  };
  return { ref, box };
}

describe("floating pictures", () => {
  it("are drawn where a file without anchors has them", async () => {
    const { ref, box } = mount();
    expect(box()).toEqual(["100.4px", "45px", "100px", "30px"]);
    await waitFor(() =>
      expect(ref.current!.getAllSheets()[0].images![0]).toHaveProperty("anchor")
    );
    expect(box()).toEqual(["100.4px", "45px", "100px", "30px"]);
  });

  it("move with rows made taller, hidden or inserted, also after undo", async () => {
    const { ref, box } = mount();
    await waitFor(() =>
      expect(ref.current!.getAllSheets()[0].images![0]).toHaveProperty("anchor")
    );
    act(() => ref.current!.setRowHeight({ 0: 49 }));
    await waitFor(() => expect(box()[1]).toBe("75px"));
    act(() => ref.current!.hideRowOrColumn(["1"], "row"));
    await waitFor(() => expect(box()[1]).toBe("55px"));
    act(() => ref.current!.insertRowOrColumn("row", 0, 1, "lefttop"));
    await waitFor(() => expect(box()[1]).toBe("75px"));
    act(() => ref.current!.handleUndo());
    await waitFor(() => expect(box()[1]).toBe("55px"));
  });

  it("on a sheet of other sizes are anchored where they are", async () => {
    const { ref, box } = mount({}, [
      {
        name: "Sheet2",
        id: "s2",
        order: 1,
        row: 60,
        column: 20,
        defaultRowHeight: 39,
        celldata: [],
        zoomRatio: 2,
        images: [
          { id: "q", src: "", left: 10, top: 130, width: 20, height: 20 },
        ],
      },
    ]);
    act(() => ref.current!.activateSheet({ id: "s2" }));
    await waitFor(() =>
      expect(ref.current!.getAllSheets()[1].images![0]).toHaveProperty("anchor")
    );
    expect(ref.current!.getAllSheets()[1].images![0]).toMatchObject({
      top: 130,
      anchor: { from: { row: 3, col: 0, rowOff: 10, colOff: 10 } },
    });
    await waitFor(() =>
      expect(box("q")).toEqual(["20px", "260px", "40px", "40px"])
    );
  });

  it("size with cells when the file says so, and keep that size moved", async () => {
    const { ref, box } = mount({ type: "1" });
    await waitFor(() =>
      expect(ref.current!.getAllSheets()[0].images![0]).toHaveProperty("anchor")
    );
    act(() => ref.current!.setRowHeight({ 2: 39 }));
    await waitFor(() => expect(box()[3]).toBe("50px"));
    act(() => {
      ref.current!.setContext((ctx: any) => {
        ctx.activeImg = "p";
      });
    });
    fireEvent.keyDown(document.querySelector(".fortune-sheet-overlay")!, {
      key: "ArrowDown",
    });
    await waitFor(() =>
      expect(box()).toEqual(["100.4px", "46px", "100px", "50px"])
    );
  });
});
