import { makeContext, input, value } from "../formula/helpers";
import { handleMerge } from "../../src/modules/toolbar";
import { createTable } from "../../src/modules/tables";
import { createDataTable } from "../../src/modules/whatIf";

const select = (ctx, row, column) => {
  ctx.luckysheet_select_save = [{ row, column }];
};

test("the link moves with the value, the first cell keeps its note", () => {
  const ctx = makeContext();
  const [sheet] = ctx.luckysheetfile;
  const link = (linkAddress) => ({ linkType: "webpage", linkAddress });
  sheet.data[0][0] = { ps: { value: "note" } };
  sheet.data[0][1] = { v: "a", m: "a", hl: { r: 0, c: 1, id: "id_1" } };
  sheet.data[0][2] = { v: "b", m: "b", hl: { r: 0, c: 2, id: "id_1" } };
  sheet.hyperlink = {
    "0_1": link("https://a.example"),
    "0_2": link("https://b.example"),
    "0_3": link("https://c.example"),
  };
  select(ctx, [0, 0], [0, 2]);
  handleMerge(ctx, "merge-all");
  expect(sheet.data[0][0]).toMatchObject({
    v: "a",
    ps: { value: "note" },
    hl: { r: 0, c: 0 },
  });
  expect(sheet.hyperlink).toEqual({
    "0_0": link("https://a.example"),
    "0_3": link("https://c.example"),
  });
});

test("cells of a table are not merged", () => {
  const ctx = makeContext();
  input(ctx, "A1", "a");
  input(ctx, "B1", "b");
  createTable(ctx, "id_1", { row: [0, 2], column: [0, 1] });
  select(ctx, [0, 0], [0, 1]);
  handleMerge(ctx, "merge-all");
  expect(ctx.config.merge ?? {}).toEqual({});
  expect(ctx.luckysheetfile[0].data[0][1].v).toBe("b");
  expect(ctx.warnDialog).toBeTruthy();
});

test("values of a data table are not merged", () => {
  const ctx = makeContext();
  input(ctx, "A1", "1");
  input(ctx, "D1", "=A1*2");
  input(ctx, "C2", "3");
  input(ctx, "C3", "4");
  createDataTable(ctx, {
    range: { row: [0, 2], column: [2, 3] },
    colInput: { r: 0, c: 0 },
  });
  select(ctx, [1, 2], [3, 3]);
  handleMerge(ctx, "merge-all");
  expect(ctx.config.merge ?? {}).toEqual({});
  expect(ctx.warnDialog).toBeTruthy();
});

// Excel: "Spill into merged cell"
test("a spill is blocked by merged cells and comes back without them", () => {
  const ctx = makeContext();
  input(ctx, "A1", "=SEQUENCE(3)");
  const values = () => ["A1", "A2", "A3"].map((a1) => value(ctx, a1));
  select(ctx, [1, 1], [0, 1]);
  handleMerge(ctx, "merge-all");
  expect(values()).toEqual(["#SPILL!", undefined, undefined]);
  handleMerge(ctx, "merge-cancel");
  expect(values()).toEqual([1, 2, 3]);
});
