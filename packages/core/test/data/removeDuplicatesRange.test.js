import { cell, input, makeContext, value } from "../formula/helpers";
import {
  analyzeDuplicates,
  removeDuplicates,
} from "../../src/modules/removeDuplicates";

const column = { row: [0, 11], column: [0, 0] };

test("empty rows below the data are no duplicates", () => {
  const ctx = makeContext();
  ["a", "b", "c"].forEach((text, i) => input(ctx, `A${i + 1}`, text));
  const { data } = ctx.luckysheetfile[0];
  expect(analyzeDuplicates(data, { range: column })).toMatchObject({
    removed: 0,
    keep: [0, 1, 2],
  });
  expect(removeDuplicates(ctx, { range: column })).toEqual({
    removed: 0,
    unique: 3,
  });
});

test("an empty sheet has nothing to compare", () => {
  const ctx = makeContext();
  expect(
    analyzeDuplicates(ctx.luckysheetfile[0].data, { range: column })
  ).toMatchObject({ removed: 0 });
});

test("links and comment threads follow their rows", () => {
  const ctx = makeContext();
  ["a", "a", "b", "c"].forEach((text, i) => input(ctx, `A${i + 1}`, text));
  const [sheet] = ctx.luckysheetfile;
  const link = (n) => ({ linkType: "webpage", linkAddress: `https://${n}` });
  sheet.hyperlink = { "1_0": link(1), "3_0": link(3), "0_4": link(0) };
  const thread = (id, r) => ({ id, r, c: 0, posts: [] });
  sheet.threadedComments = [thread("gone", 1), thread("kept", 3)];
  expect(removeDuplicates(ctx, { range: column }).removed).toBe(1);
  expect(value(ctx, "A3")).toBe("c");
  expect(sheet.hyperlink).toEqual({ "2_0": link(3), "0_4": link(0) });
  expect(sheet.threadedComments).toEqual([thread("kept", 2)]);
});

test("read-only cells of the range refuse the command", () => {
  const ctx = makeContext();
  ["a", "a", "b"].forEach((text, i) => input(ctx, `A${i + 1}`, text));
  ctx.config.cellReadOnly = { "2_0": 1 };
  expect(removeDuplicates(ctx, { range: column }).removed).toBe(0);
  expect(cell(ctx, "A2").v).toBe("a");
});
