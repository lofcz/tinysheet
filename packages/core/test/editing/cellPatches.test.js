import { applyPatches, enablePatches } from "immer";
import { makeHost, sheetOf } from "./historyHarness";
import { applyContextPatches } from "../../src/modules/history";

enablePatches();

const cell = (v) => Object.freeze({ v });
const at = (r, ...rest) => ["luckysheetfile", 0, "data", r, ...rest];
const put = (r, c, value) => ({ op: "replace", path: at(r, c), value });

test.each([
  ["cells", [put(0, 0, cell(1)), put(3, 1, cell(2)), put(0, 0, null)]],
  [
    "a longer and a shorter row",
    [
      put(1, 0, cell(1)),
      { op: "add", path: at(1, 4), value: cell("new") },
      { op: "replace", path: at(2, "length"), value: 2 },
      { op: "add", path: at(2, 1), value: cell("between") },
    ],
  ],
  [
    "a whole row and its cells",
    [
      put(0, 0, cell(1)),
      {
        op: "replace",
        path: at(0),
        value: Object.freeze([cell("row"), null, null, null]),
      },
      put(0, 1, cell(3)),
      {
        op: "replace",
        path: at(2),
        value: Object.freeze([null, cell("other"), null, null]),
      },
    ],
  ],
  [
    "a cell and what is in it",
    [
      put(0, 0, cell(1)),
      { op: "add", path: at(0, 0, "f"), value: "=A2" },
      put(0, 1, cell(2)),
      { op: "replace", path: at(0, 0, "v"), value: 7 },
    ],
  ],
  [
    "a cell in a row that is replaced and moved",
    [
      put(1, 0, cell(1)),
      { op: "add", path: at(1), value: [cell("row"), null, null, null] },
      put(1, 1, cell(3)),
      { op: "remove", path: at(0) },
      put(0, 2, cell(4)),
    ],
  ],
  [
    "a sheet that comes before",
    [
      put(0, 0, cell(1)),
      { op: "remove", path: ["luckysheetfile", 0] },
      put(0, 1, cell(2)),
    ],
  ],
])("patches of %s are applied as immer does", (_name, patches) => {
  const { ctx } = makeHost({ rows: 5, cols: 4 });
  const given = JSON.stringify(patches);
  const next = applyContextPatches(ctx, patches);
  expect(next.luckysheetfile).toEqual(
    applyPatches({ luckysheetfile: ctx.luckysheetfile }, patches).luckysheetfile
  );
  expect(JSON.stringify(patches)).toBe(given);
  expect(sheetOf(ctx).data[0]?.[0]).toBeNull();
});
