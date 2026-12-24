import { cell, input, makeContext, value } from "../formula/helpers";
import {
  findAllMatches,
  replaceAllMatches,
  replaceNextMatch,
} from "../../src/modules/searchReplace";
import { setNumberSeparators } from "../../src/modules/format";
import { protectSheet } from "../../src/modules/protection";

function select(ctx, r, c, r2 = r, c2 = c) {
  ctx.luckysheet_select_save = [
    { row: [r, r2], column: [c, c2], row_focus: r, column_focus: c },
  ];
}

function unlock(ctx, a1, sheetId) {
  const target = cell(ctx, a1, sheetId);
  target.lo = 0;
}

describe("Replace and protected cells", () => {
  test("Replace All leaves locked cells of a protected sheet alone", () => {
    const ctx = makeContext();
    input(ctx, "A1", "apple");
    input(ctx, "A2", "apple");
    unlock(ctx, "A1");
    protectSheet(ctx, "id_1", {});
    select(ctx, 0, 0);
    expect(replaceAllMatches(ctx, "apple", "pear")).toBe(1);
    expect(value(ctx, "A1")).toBe("pear");
    expect(value(ctx, "A2")).toBe("apple");
    expect(ctx.protectionAlert).toBeUndefined();
  });

  test("the message of the protection comes when nothing could be replaced", () => {
    const ctx = makeContext();
    input(ctx, "A2", "apple");
    protectSheet(ctx, "id_1", {});
    select(ctx, 0, 0);
    expect(replaceAllMatches(ctx, "apple", "pear")).toBe(0);
    expect(value(ctx, "A2")).toBe("apple");
    expect(ctx.protectionAlert).toBeTruthy();
  });

  test("in the workbook the protection of each sheet counts", () => {
    const ctx = makeContext();
    input(ctx, "A1", "apple");
    input(ctx, "A1", "apple", "id_2");
    protectSheet(ctx, "id_2", {});
    select(ctx, 0, 0);
    expect(replaceAllMatches(ctx, "apple", "pear", { scope: "workbook" })).toBe(
      1
    );
    expect(value(ctx, "A1")).toBe("pear");
    expect(value(ctx, "A1", "id_2")).toBe("apple");
  });

  test("read-only rows, columns and cells of any sheet", () => {
    const ctx = makeContext();
    input(ctx, "A1", "apple");
    input(ctx, "B1", "apple");
    input(ctx, "A1", "apple", "id_2");
    input(ctx, "A2", "apple", "id_2");
    ctx.config.colReadOnly = { 1: 1 };
    ctx.luckysheetfile[0].config = ctx.config;
    ctx.luckysheetfile[1].config = { rowReadOnly: { 0: 1 } };
    select(ctx, 0, 0);
    expect(replaceAllMatches(ctx, "apple", "pear", { scope: "workbook" })).toBe(
      2
    );
    expect(value(ctx, "B1")).toBe("apple");
    expect(value(ctx, "A1", "id_2")).toBe("apple");
    expect(value(ctx, "A2", "id_2")).toBe("pear");
    expect(ctx.config.colReadOnly).toEqual({ 1: 1 });
  });

  test("Replace stays on a locked match", () => {
    const ctx = makeContext();
    input(ctx, "A1", "apple");
    input(ctx, "A2", "apple");
    protectSheet(ctx, "id_1", {});
    select(ctx, 0, 0);
    expect(replaceNextMatch(ctx, "apple", "pear").replaced).toBe(0);
    expect(value(ctx, "A1")).toBe("apple");
    expect(ctx.luckysheet_select_save[0].row).toEqual([0, 0]);
    expect(ctx.protectionAlert).toBeTruthy();
  });

  test("a cancelled edit is not counted", () => {
    const ctx = makeContext();
    input(ctx, "A1", "apple");
    ctx.hooks = { beforeUpdateCell: () => false };
    select(ctx, 0, 0);
    expect(replaceAllMatches(ctx, "apple", "pear")).toBe(0);
  });
});

describe("Replace works on the text of the formula bar", () => {
  afterEach(() => setNumberSeparators());

  test("numbers in a decimal-comma locale stay numbers", () => {
    setNumberSeparators({ decimal: ",", group: " " });
    const ctx = makeContext();
    input(ctx, "A1", "1,5");
    expect(value(ctx, "A1")).toBe(1.5);
    select(ctx, 0, 0);
    expect(findAllMatches(ctx, "1,5", { lookIn: "formulas" })).toHaveLength(1);
    replaceAllMatches(ctx, "5", "6");
    expect(cell(ctx, "A1")).toMatchObject({ v: 1.6, m: "1,6" });
  });

  test("percentages keep their size and hidden digits", () => {
    const ctx = makeContext();
    input(ctx, "A1", "500%");
    input(ctx, "A2", "12%");
    cell(ctx, "A2").v = 0.12345;
    select(ctx, 0, 0);
    expect(replaceAllMatches(ctx, "5", "6")).toBe(2);
    expect(value(ctx, "A1")).toBe(6);
    expect(value(ctx, "A2")).toBeCloseTo(0.12346, 10);
  });

  test("spilled results are not overwritten", () => {
    const ctx = makeContext();
    input(ctx, "A1", "=SEQUENCE(3)");
    expect(value(ctx, "A2")).toBe(2);
    select(ctx, 0, 0);
    replaceAllMatches(ctx, "2", "7");
    expect(value(ctx, "A1")).toBe(1);
    expect(value(ctx, "A2")).toBe(2);
  });
});
