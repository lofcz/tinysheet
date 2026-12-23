import { getCurrentRegion } from "../../src/modules/navigation";

const region = (rows, r, c) =>
  getCurrentRegion(
    (row, col) => rows[row]?.[col] === "x",
    r,
    c,
    rows.length,
    rows[0].length
  );

describe("the current region", () => {
  test("grows over diagonal neighbours", () => {
    expect(region(["x....", ".x...", "..x..", ".....", "....x"], 0, 0)).toEqual(
      { row: [0, 2], column: [0, 2] }
    );
    expect(region(["..x", ".x.", "x.."], 1, 1)).toEqual({
      row: [0, 2],
      column: [0, 2],
    });
    expect(region(["x..", "...", "..."], 2, 2)).toBeNull();
  });

  test("of a long table is found at once", () => {
    const rows = 200000;
    const start = Date.now();
    expect(
      getCurrentRegion((r, c) => c === 0 || c === 1, 0, 0, rows, 5)
    ).toEqual({ row: [0, rows - 1], column: [0, 1] });
    expect(Date.now() - start).toBeLessThan(5000);
  });
});
