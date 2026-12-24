import { makeContext } from "../formula/helpers";
import { select } from "../clipboard/helpers";
import { getGoToSpecialRanges } from "../../src/modules/goTo";

test("precedents that touch are one range", () => {
  const n = 6000;
  const ctx = makeContext({ rows: n, cols: 6 });
  const { data } = ctx.luckysheetfile[0];
  for (let r = 0; r < n; r += 1)
    data[r][3] = { v: 1, f: `=A${r + 1}*B${r + 1}` };
  data[0][4] = { v: 1, f: "=F2" };
  select(ctx, "D1", `E${n}`);
  expect(getGoToSpecialRanges(ctx, "precedents")).toEqual([
    { row: [0, n - 1], column: [0, 1] },
    { row: [1, 1], column: [5, 5] },
  ]);
});
