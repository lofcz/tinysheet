import { cell, makeContext, value } from "../formula/helpers";
import { copy, mockClipboard, paste, written } from "./helpers";
import { parseClipboardHtml } from "../../src/modules/clipboard";

beforeEach(mockClipboard);

/** A2:A4 is one cell next to x, y, z; a filter hides row 2. */
function filtered(first) {
  const ctx = makeContext();
  const [file] = ctx.luckysheetfile;
  const mc = { r: 1, c: 0 };
  file.data[1][0] = { ...first, mc: { ...mc, rs: 3, cs: 1 } };
  file.data[2][0] = { mc };
  file.data[3][0] = { mc };
  ["x", "y", "z"].forEach((v, i) => (file.data[1 + i][1] = { v, m: v }));
  ctx.config = {
    merge: { "1_0": { ...mc, rs: 3, cs: 1 } },
    rowhidden: { 1: 0 },
  };
  file.config = ctx.config;
  file.advancedFilter = { hidden: [1] };
  return ctx;
}

test("a merged cell whose first row is filtered out is copied for the rest", () => {
  const ctx = filtered({ v: "m", m: "m" });
  copy(ctx, "A2", "B4");
  expect(written.text).toBe("m\ty\r\n\tz");
  const { cells } = parseClipboardHtml(written.html);
  expect(cells.map((row) => row.map((c) => c?.v ?? null))).toEqual([
    ["m", "y"],
    [null, "z"],
  ]);
  paste(ctx, "D1");
  expect([value(ctx, "D1"), value(ctx, "E1"), value(ctx, "E2")]).toEqual([
    "m",
    "y",
    "z",
  ]);
  expect(ctx.config.merge["0_3"]).toEqual({ r: 0, c: 3, rs: 2, cs: 1 });
});

test("its formula goes on reading the same cells", () => {
  const ctx = filtered({ v: 1, m: "1", f: "=C2" });
  copy(ctx, "A2", "B4");
  paste(ctx, "A6");
  // two rows lower than the merged cell, read from the row it is copied for
  expect(cell(ctx, "A6").f).toBe("=C6");
});

test("a page of many style sheets is read in linear time", () => {
  const styles = Array.from(
    { length: 6000 },
    (_, i) => `<style>.a${i}{color:#ff0000}</style>`
  ).join("");
  const start = Date.now();
  const parsed = parseClipboardHtml(
    `${styles}<table><tr><td class="a5999">1</td></tr></table>`
  );
  expect(parsed.cells[0][0].fc).toBe("#ff0000");
  expect(Date.now() - start).toBeLessThan(3000);
});
