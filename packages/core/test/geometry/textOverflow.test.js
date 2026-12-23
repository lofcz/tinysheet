import { makeContext } from "../formula/helpers";
import { Canvas } from "../../src/canvas";

/** Columns a long text in B1 runs over, with `neighbour` in D1. */
function overflow(neighbour) {
  const ctx = makeContext({ rows: 1, cols: 8 });
  ctx.visibledatarow = [20];
  ctx.visibledatacolumn = Array.from({ length: 8 }, (_, i) => (i + 1) * 50);
  ctx.luckysheetfile[0].data[0][3] = neighbour;
  const canvas = new Canvas(document.createElement("canvas"), ctx);
  const trace = canvas.cellOverflow_trace(0, 1, 2, "backward", "1", 230);
  return trace.success ? trace.c : trace.c - 1;
}

describe("text running over the next cells", () => {
  test("passes blank cells", () => {
    expect(overflow(null)).toBe(5);
    expect(overflow({ bg: "#ff0000" })).toBe(5);
    expect(overflow({ v: "" })).toBe(5);
  });

  test("stops at any content", () => {
    expect(overflow({ v: "x" })).toBe(2);
    expect(overflow({ v: 5, m: "5" })).toBe(2);
    expect(overflow({ v: 0, m: "0" })).toBe(2);
    expect(overflow({ v: false, m: "FALSE" })).toBe(2);
    expect(overflow({ f: '=""', v: "", m: "" })).toBe(2);
    expect(
      overflow({ ct: { fa: "General", t: "inlineStr", s: [{ v: "rich" }] } })
    ).toBe(2);
    expect(
      overflow({ img: { src: "data:image/png;base64,AA==" }, v: "" })
    ).toBe(2);
  });
});
