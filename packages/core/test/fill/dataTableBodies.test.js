import { input, makeContext, values } from "../formula/helpers";
import { select } from "../clipboard/helpers";
import { fillSelectionFromEdge } from "../../src/modules/dropCell";
import { removeDuplicates } from "../../src/modules/removeDuplicates";
import "../../src";

function table() {
  const ctx = makeContext();
  ["B2", "C2", "B3", "C3", "B4", "C4"].forEach((a1, i) =>
    input(ctx, a1, i < 2 ? "1" : "5")
  );
  ctx.luckysheetfile[0].dataTables = [
    {
      id: "t",
      range: { row: [1, 3], column: [0, 2] },
      rowInput: { r: 8, c: 0 },
      colInput: { r: 9, c: 0 },
    },
  ];
  return ctx;
}
const unchanged = [
  [1, 1],
  [5, 5],
  [5, 5],
];

test("filling does not change a part of a data table", () => {
  const ctx = table();
  select(ctx, "B2", "B3");
  expect(fillSelectionFromEdge(ctx, "down")).toBe(false);
  expect(values(ctx, "B2", "C4")).toEqual(unchanged);
  expect(ctx.warnDialog).toBeTruthy();
});

test("nor does Remove Duplicates", () => {
  const ctx = table();
  const { removed, error } = removeDuplicates(ctx, {
    range: { row: [2, 3], column: [1, 2] },
  });
  expect(removed).toBe(0);
  expect(error).toBeTruthy();
  expect(values(ctx, "B2", "C4")).toEqual(unchanged);
});
