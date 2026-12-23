import { makeContext } from "../formula/helpers";
import { overShowComment } from "../../src/modules/comment";
import { getCellRowColumn } from "../../src/modules/hyperlink";

function hover({ scrollY = 0, scrollTop = 0, frozenRows = 0, clientY }) {
  const ctx = makeContext({ rows: 40, cols: 4 });
  ctx.visibledatarow = Array.from({ length: 40 }, (_, i) => (i + 1) * 20);
  ctx.visibledatacolumn = [70, 140, 210, 280];
  ctx.rowHeaderWidth = 40;
  ctx.columnHeaderHeight = 20;
  ctx.zoomRatio = 1;
  ctx.scrollTop = scrollTop;
  ctx.scrollLeft = 0;
  const horizontal = {
    freezenhorizontaldata: [frozenRows * 20, frozenRows, 0],
  };
  ctx.getRefs = () => ({
    globalCache: { freezen: frozenRows ? { id_1: { horizontal } } : {} },
  });
  ctx.luckysheetfile[0].data[2][0] = { ps: { value: "third" } };
  const container = document.createElement("div");
  const area = document.createElement("div");
  area.className = "fortune-cell-area";
  container.append(area);
  // the overlay starts at the top of the window, its cells below the header
  container.getBoundingClientRect = () => ({ left: 0, top: 0 });
  area.getBoundingClientRect = () => ({ left: 40, top: 20 });
  const e = { clientX: 50, clientY, pageX: 50, pageY: clientY + scrollY };
  const bars = [{ scrollLeft: 0 }, { scrollTop }];
  overShowComment(ctx, e, ...bars, container);
  return {
    note: ctx.hoveredCommentBox?.rc,
    cell: getCellRowColumn(ctx, e, container, ...bars),
  };
}

describe("the cell under the pointer", () => {
  test("on a page that is scrolled", () => {
    expect(hover({ clientY: 70 })).toEqual({
      note: "2_0",
      cell: { r: 2, c: 0 },
    });
    expect(hover({ clientY: 70, scrollY: 300 })).toEqual({
      note: "2_0",
      cell: { r: 2, c: 0 },
    });
  });

  test("in the frozen rows of a scrolled sheet", () => {
    expect(hover({ clientY: 70, scrollTop: 200, frozenRows: 3 })).toEqual({
      note: "2_0",
      cell: { r: 2, c: 0 },
    });
    expect(hover({ clientY: 90, scrollTop: 200, frozenRows: 3 }).cell).toEqual({
      r: 13,
      c: 0,
    });
  });
});
