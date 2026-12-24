import { cell, input, makeContext, value } from "./helpers";

// In Excel the result of a formula is not read as if it had been typed:
// ="007" is a text of three characters (Microsoft, "TEXT function": the
// function converts numbers to text).

test("text that looks like a number, a date or a logical stays text", () => {
  const ctx = makeContext();
  ["007", "16.0", "1E3", " 7", "1/2", "5%", "TRUE", "-3"].forEach((text, i) => {
    input(ctx, `A${i + 1}`, `="${text}"`);
    input(ctx, `B${i + 1}`, `=ISTEXT(A${i + 1})`);
    expect(cell(ctx, `A${i + 1}`)).toMatchObject({ v: text, m: text });
    expect(value(ctx, `B${i + 1}`)).toBe(true);
  });
  input(ctx, "C1", "=SUM(A1:A8)");
  expect(value(ctx, "C1")).toBe(0);
  input(ctx, "C2", '=A1&"x"');
  expect(value(ctx, "C2")).toBe("007x");
  input(ctx, "C3", "=A2+1");
  expect(value(ctx, "C3")).toBe(17);
});

test("spilled text, too", () => {
  const ctx = makeContext();
  input(ctx, "A1", '=TEXT(SEQUENCE(3),"0.0")');
  expect(["A1", "A2", "A3"].map((a) => value(ctx, a))).toEqual([
    "1.0",
    "2.0",
    "3.0",
  ]);
  input(ctx, "C1", '={"a";"1/2";"TRUE";"=1+1"}');
  expect(["C2", "C3", "C4"].map((a) => cell(ctx, a).m)).toEqual([
    "1/2",
    "TRUE",
    "=1+1",
  ]);
  input(ctx, "E1", "=COUNT(A1:C4)");
  expect(value(ctx, "E1")).toBe(0);
  input(ctx, "E2", '=TEXTJOIN(",",TRUE,A1:A3)');
  expect(value(ctx, "E2")).toBe("1.0,2.0,3.0");
});

test("a recalculated text is text again", () => {
  const ctx = makeContext();
  input(ctx, "A1", "5");
  input(ctx, "B1", '=TEXT(A1,"000")');
  input(ctx, "C1", "=LEN(B1)");
  input(ctx, "A1", "7");
  expect(value(ctx, "B1")).toBe("007");
  expect(value(ctx, "C1")).toBe(3);
});
