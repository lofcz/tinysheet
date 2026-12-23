import { input, makeContext, value } from "./helpers";

test("SUBTOTAL counts take error values like COUNT and COUNTA", () => {
  const ctx = makeContext();
  input(ctx, "A1", "1");
  input(ctx, "A2", "=NA()");
  input(ctx, "A3", "x");
  const results = [2, 3, 102, 103, 1, 9].map((code, i) => {
    input(ctx, `C${i + 1}`, `=SUBTOTAL(${code},A1:A5)`);
    return value(ctx, `C${i + 1}`);
  });
  expect(results).toEqual([1, 3, 1, 3, "#N/A", "#N/A"]);
});

test("references to the whole grid are read in the used part", () => {
  const ctx = makeContext();
  input(ctx, "B2", "3");
  input(ctx, "C3", "=NA()");
  const start = Date.now();
  input(ctx, "A1", "=SUM(B1:XFD2)+SUM(B1:B1048576)");
  input(ctx, "A2", "=SUM(IFERROR('My Sheet'!A1:XFD1048576,0))");
  input(ctx, "A3", "=SUBTOTAL(3,B1:XFD1048576)");
  input(ctx, "A4", "=ISFORMULA(B1:XFD1048576)");
  input(ctx, "A5", "=ROWS(B1:XFD1048576)");
  expect(Date.now() - start).toBeLessThan(5000);
  expect(value(ctx, "A1")).toBe(6);
  expect(value(ctx, "A2")).toBe(0);
  expect(value(ctx, "A3")).toBe(2);
  expect(value(ctx, "A4")).toBe("#NUM!");
  expect(value(ctx, "A5")).toBe(1048576);
});
