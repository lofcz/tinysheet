import { input, makeContext, values } from "./helpers";

// The sheet has 12 rows: it grows for the array, whose cells show #SPILL!
// until then.
test("an array that read a blank cell follows a spill the sheet grows for", () => {
  const ctx = makeContext();
  input(ctx, "D1", "=A12:B12");
  expect(values(ctx, "D1", "E1")).toEqual([[0, 0]]);
  input(ctx, "B12", "=SEQUENCE(3,1,0)");
  expect(ctx.luckysheetfile[0].data.length).toBeGreaterThan(12);
  expect(values(ctx, "B12", "B14")).toEqual([[0], [1], [2]]);
  expect(values(ctx, "D1", "E1")).toEqual([[0, 0]]);
});

test.each([
  ["30", 30],
  ["=10*3", 30],
])("an array grows the sheet by the number just entered (%s)", (text, n) => {
  const ctx = makeContext();
  input(ctx, "A1", "2");
  input(ctx, "D1", "=SEQUENCE(A1)");
  input(ctx, "F1", "=SUM(D:D)");
  input(ctx, "A1", text);
  expect(values(ctx, "D1", "D2")).toEqual([[1], [2]]);
  expect(values(ctx, "D30", "D31")).toEqual([[n], [undefined]]);
  expect(values(ctx, "F1", "F1")).toEqual([[465]]);
});
