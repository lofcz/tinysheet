import { makeContext, input, value, values } from "../formula/helpers";
import { deleteCells, insertCells } from "../../src/modules/shiftCells";

const column = (ctx, to) => values(ctx, "A1", to).map(([v]) => v ?? null);

function setup() {
  const ctx = makeContext();
  input(ctx, "A1", "=SEQUENCE(4)");
  input(ctx, "A6", "below");
  input(ctx, "C1", "=SUM(A1#)");
  return ctx;
}

describe("cells shifted in a spill range", () => {
  test("an inserted cell is spilled into", () => {
    const ctx = setup();
    insertCells(ctx, { row: [1, 1], column: [0, 0] }, "down");
    expect(column(ctx, "A7")).toEqual([1, 2, 3, 4, null, null, "below"]);
    expect(value(ctx, "C1")).toBe(10);
  });

  test("a deleted cell comes back", () => {
    const ctx = setup();
    deleteCells(ctx, { row: [1, 1], column: [0, 0] }, "up");
    expect(column(ctx, "A5")).toEqual([1, 2, 3, 4, "below"]);
  });

  test("the spill goes with its formula", () => {
    const ctx = setup();
    deleteCells(ctx, { row: [0, 0], column: [0, 0] }, "up");
    expect(column(ctx, "A6")).toEqual([null, null, null, null, "below", null]);
  });

  test("the formula moves and spills from its new place", () => {
    const ctx = setup();
    insertCells(ctx, { row: [0, 0], column: [0, 0] }, "right");
    expect(values(ctx, "A1", "B5")).toEqual([
      [undefined, 1],
      [undefined, 2],
      [undefined, 3],
      [undefined, 4],
      [undefined, undefined],
    ]);
  });
});
