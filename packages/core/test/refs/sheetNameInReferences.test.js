import { makeContext, input, value } from "../formula/helpers";
import { getRangetxt } from "../../src/modules/cell";
import { generateRandomSheetName } from "../../src/utils";

const reference = (name) => {
  const ctx = makeContext();
  ctx.luckysheetfile[1].name = name;
  return getRangetxt(ctx, "id_2", { row: [0, 0], column: [0, 0] }, "id_1");
};

describe("references to another sheet", () => {
  test.each([
    ["Data", "Data!A1"],
    ["Žáci", "Žáci!A1"],
    ["My Sheet", "'My Sheet'!A1"],
    ["Q1-2024", "'Q1-2024'!A1"],
    ["2024", "'2024'!A1"],
    ["A1", "'A1'!A1"],
    ["R1C1", "'R1C1'!A1"],
    ["TRUE", "'TRUE'!A1"],
    ["it's", "'it''s'!A1"],
  ])("%s", (name, expected) => {
    expect(reference(name)).toBe(expected);
  });

  test("work in a formula", () => {
    const ctx = makeContext();
    ctx.luckysheetfile[1].name = "Q1-2024";
    input(ctx, "A1", "7", "id_2");
    const ref = getRangetxt(
      ctx,
      "id_2",
      { row: [0, 0], column: [0, 0] },
      "id_1"
    );
    input(ctx, "B1", `=${ref}*2`);
    expect(value(ctx, "B1")).toBe(14);
  });
});

describe("the name of a new sheet", () => {
  const next = (...names) =>
    generateRandomSheetName(
      names.map((name) => ({ name })),
      false,
      makeContext()
    );

  test("is not taken, whatever the case", () => {
    expect(next("Sheet1", "Sheet2")).toBe("Sheet3");
    expect(next("Sheet7")).toBe("Sheet8");
    expect(next("a", "sheet3")).toBe("Sheet4");
  });

  test("ignores numbers that cannot be counted on", () => {
    expect(next("Sheet1e999")).toBe("Sheet2");
    expect(next("Sheet99999999999999999999")).toBe("Sheet2");
  });
});
