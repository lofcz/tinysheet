import { cellAt, makeHost, sheetOf, type } from "../editing/historyHarness";
import { advancedFilter } from "../../src/modules/advancedFilter";
import { mergeCells } from "../../src/modules/merge";

function setup(merged) {
  const host = makeHost();
  ["Name", "x", "y"].forEach((v, i) => type(host, `A${i + 1}`, v));
  type(host, "D2", "old");
  host.act((d) => mergeCells(d, "id_1", [merged], "merge-all"));
  host.act((d) =>
    advancedFilter(d, {
      list: { row: [0, 2], column: [0, 0] },
      action: "copy",
      copyTo: { row: [0, 0], column: [3, 3] },
    })
  );
  return host;
}
const texts = (host) =>
  ["D1", "D2", "D3"].map((a1) => cellAt(host.ctx, a1)?.v ?? null);

test("records copied over merged cells split them, as a paste does", () => {
  const host = setup({ row: [1, 2], column: [3, 3] });
  expect(texts(host)).toEqual(["Name", "x", "y"]);
  expect(sheetOf(host.ctx).config.merge).toEqual({});
  expect(cellAt(host.ctx, "D3").mc).toBeUndefined();
});

test("records are not copied over a part of merged cells", () => {
  const host = setup({ row: [1, 2], column: [3, 4] });
  expect(texts(host)).toEqual([null, "old", null]);
  expect(host.ctx.warnDialog).toBe(
    "Cannot perform this operation on partially merged cells"
  );
  expect(cellAt(host.ctx, "D2").mc).toEqual({ r: 1, c: 3, rs: 2, cs: 2 });
});
