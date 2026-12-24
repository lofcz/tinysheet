import { getRegStr } from "../../src/modules/splitColumn";

/** The checkboxes of the old dialog, as getRegStr reads them. */
const symbols = (checked, other = "") =>
  ["Tab", "semicolon", "comma", "space", "other", "splitsimple"].map((id) => ({
    childNodes: [{ id, checked: checked.includes(id) }, null, { value: other }],
  }));
const split = (text, checked, other) =>
  text.split(new RegExp(getRegStr("", symbols(checked, other)), "g"));

describe("getRegStr", () => {
  test("a delimiter of the user is text, not a pattern", () => {
    expect(split("a.b|c", ["other"], ".")).toEqual(["a", "b|c"]);
    expect(split("a|b.c", ["other"], "|")).toEqual(["a", "b.c"]);
    expect(split("a(b", ["other"], "(")).toEqual(["a", "b"]);
  });

  test("delimiters in a row count as one", () => {
    expect(
      split("a;, b|c", ["semicolon", "comma", "space", "splitsimple"])
    ).toEqual(["a", "b|c"]);
  });

  test("a space is a space only", () => {
    expect(split("a\tb c", ["space"])).toEqual(["a\tb", "c"]);
    expect(getRegStr("", symbols([]))).toBe("");
  });
});
