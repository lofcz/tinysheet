import "../../src";
import { opToPatch, patchToOp } from "../../src/utils/patch";
import { insertRowCol } from "../../src/modules/rowcol";
import { produceWithHistory } from "../../src/modules/history";
import { makeHost } from "../editing/historyHarness";

test("rows changed on a sheet that is not shown leave the shown one alone", () => {
  const { ctx, cache } = makeHost();
  const file = ctx.luckysheetfile[1];
  const merged = { r: 3, c: 0, rs: 2, cs: 1 };
  file.config = { merge: { "3_0": merged } };
  file.data[3][0] = { v: 1, mc: merged };
  file.data[4][0] = { mc: { r: 3, c: 0 } };
  const op = {
    type: "row",
    index: 1,
    count: 1,
    direction: "lefttop",
    id: "id_2",
  };
  const { result, recorded } = produceWithHistory(
    ctx,
    (draft) => insertRowCol(draft, op),
    { insertRowColOp: op },
    cache
  );
  const ops = patchToOp(result, recorded.patches, { insertRowColOp: op });
  expect(ops.length).toBeGreaterThan(1);
  expect(ops.filter(({ id }) => id !== "id_2")).toEqual([]);
  expect(ops.at(-1)).toEqual({
    op: "replace",
    id: "id_2",
    path: ["data", 4, 0, "mc"],
    value: { ...merged, r: 4 },
  });
});

test("rows that come back on another sheet bring its cells", () => {
  const { ctx } = makeHost();
  ctx.luckysheetfile[0].data[1][0] = { v: "shown" };
  ctx.luckysheetfile[1].data[1][0] = { v: "back" };
  const ops = patchToOp(ctx, [], {
    insertRowColOp: {
      type: "row",
      index: 1,
      count: 1,
      direction: "lefttop",
      id: "id_2",
    },
    restoreDeletedCells: true,
  });
  expect(ops.filter(({ op }) => op === "replace")).toEqual([
    { op: "replace", id: "id_2", path: ["data", 1, 0], value: { v: "back" } },
  ]);
});

test("a change inside a picture does not replace the list of pictures", () => {
  const { ctx } = makeHost();
  const change = (path, value) =>
    opToPatch(ctx, [{ op: "replace", id: "id_1", path, value }])[0].map(
      (patch) => patch.path
    );
  expect(change(["images", 0, "left"], 5)).toEqual([
    ["luckysheetfile", 0, "images", 0, "left"],
  ]);
  expect(change(["images"], [])).toEqual([
    ["luckysheetfile", 0, "images"],
    ["insertedImgs"],
  ]);
});
