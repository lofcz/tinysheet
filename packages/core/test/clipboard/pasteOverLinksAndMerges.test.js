import { contextFactory } from "../factories/context";
import { pasteClipboardContent } from "../../src/events/paste";
import { mergeCells } from "../../src/modules/merge";
import { select, sheetOf } from "./helpers";

const grid = () => Array.from({ length: 6 }, () => Array(5).fill(null));

function context() {
  return contextFactory({
    luckysheetfile: [{ id: "id_1", name: "Sheet1", data: grid(), config: {} }],
    luckysheetCellUpdate: [],
  });
}

test("a table pasted over links takes them away", () => {
  const ctx = context();
  const link = { linkType: "webpage", linkAddress: "https://example.com" };
  const sheet = sheetOf(ctx, "id_1");
  sheet.hyperlink = { "0_0": link, "1_1": link, "3_3": link };
  select(ctx, "A1");
  pasteClipboardContent(
    ctx,
    "<table><tr><td>1</td><td>2</td></tr><tr><td>3</td><td>4</td></tr></table>",
    ""
  );
  expect(sheet.hyperlink).toEqual({ "3_3": link });
});

test("text pasted over merged cells leaves nothing under them", () => {
  const ctx = context();
  mergeCells(ctx, "id_1", [{ row: [0, 0], column: [0, 1] }], "merge-all");
  select(ctx, "A1", "B1");
  pasteClipboardContent(ctx, "", "1\t2\n3\t4");
  const { data } = sheetOf(ctx, "id_1");
  expect(data[0][0]).toMatchObject({ v: 1, mc: { rs: 1, cs: 2 } });
  expect(data[0][1]).toEqual({ mc: { r: 0, c: 0 } });
  expect(data[1].slice(0, 2).map((cell) => cell.v)).toEqual([3, 4]);
});
