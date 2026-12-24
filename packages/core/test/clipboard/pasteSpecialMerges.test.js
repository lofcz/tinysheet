import { contextFactory } from "../factories/context";
import { handlePasteSpecial } from "../../src/events/paste";
import { groupValuesRefresh } from "../../src/modules/formula";
import { copy, mockClipboard, select, sheetOf } from "./helpers";

const number = (v) => ({ v, m: String(v), ct: { fa: "General", t: "n" } });

function context(cells, merge = {}) {
  const data = Array.from({ length: 8 }, () => Array(6).fill(null));
  Object.entries(cells).forEach(([key, cell]) => {
    const [r, c] = key.split("_").map(Number);
    data[r][c] = cell;
  });
  const config = { merge };
  return contextFactory({
    luckysheetfile: [{ id: "id_1", name: "Sheet1", data, config }],
    config,
    luckysheetCellUpdate: [],
  });
}

function pasteSpecial(ctx, at, options) {
  select(ctx, ...at.split(":"));
  handlePasteSpecial(ctx, options);
  groupValuesRefresh(ctx);
  return sheetOf(ctx, "id_1");
}

const merged = {
  "0_0": { ...number(3), mc: { r: 0, c: 0, rs: 1, cs: 2 } },
  "0_1": { mc: { r: 0, c: 0 } },
};
const area = { "0_0": { r: 0, c: 0, rs: 1, cs: 2 } };

beforeEach(mockClipboard);

test("skipped blanks leave no part of a merged area that is gone", () => {
  const ctx = context({ ...merged, "4_0": number(1) }, area);
  copy(ctx, "A5", "B5");
  const { data, config } = pasteSpecial(ctx, "A1:B1", { skipBlanks: true });
  expect(config.merge).toEqual({});
  expect(data[0][0]).toMatchObject({ v: 1 });
  expect(data[0][0].mc).toBeUndefined();
  expect(data[0][1]).toBeNull();
});

test("an operation leaves nothing under a pasted merged area", () => {
  const ctx = context({ ...merged, "4_0": number(2), "4_1": number(9) }, area);
  copy(ctx, "A1", "B1");
  const { data, config } = pasteSpecial(ctx, "A5", { operation: "add" });
  expect(config.merge["4_0"]).toMatchObject({ rs: 1, cs: 2 });
  expect(data[4][0].v).toBe(5);
  expect(data[4][1].mc).toEqual({ r: 4, c: 0 });
  expect(data[4][1]).not.toHaveProperty("v");
});

test("pasted formats keep what the merged area covers", () => {
  const ctx = context({ ...merged, "4_0": number(2), "4_1": number(9) }, area);
  copy(ctx, "A1", "B1");
  const { data } = pasteSpecial(ctx, "A5", { paste: "formats" });
  expect(data[4][1]).toMatchObject({ v: 9, mc: { r: 4, c: 0 } });
});

test("a formula is shown in the formats pasted on it", () => {
  const ctx = context({
    "0_0": { v: 0.1, m: "10%", ct: { fa: "0%", t: "n" } },
    "1_0": { ...number(0.5), f: "=1/2" },
  });
  copy(ctx, "A1", "A1");
  const { data } = pasteSpecial(ctx, "A2", { paste: "formats" });
  expect(data[1][0]).toMatchObject({ f: "=1/2", v: 0.5, m: "50%" });
});
