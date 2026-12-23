import { input, makeContext } from "../formula/helpers";
import { computePivot } from "../../src/modules/pivot";

function shown(op, value) {
  const ctx = makeContext();
  [
    ["Region", "Sales"],
    ["a", "5"],
    ["b", "9"],
    ["c", "5"],
    ["d", "1"],
    ["e", "5"],
  ].forEach((row, r) =>
    row.forEach((text, c) => input(ctx, `${"AB"[c]}${r + 1}`, text))
  );
  const { built } = computePivot(ctx, {
    id: "p",
    name: "P",
    source: { sheetId: "id_1", range: { row: [0, 5], column: [0, 1] } },
    rows: ["Region"],
    columns: [],
    filters: [],
    values: [{ field: "Sales", aggregate: "sum" }],
    fields: { Region: { valueFilter: { op, valueIndex: 0, value } } },
    options: {},
  });
  return [...built.rowTree.children.values()].map((n) => n.item.label).sort();
}

test("top and bottom filters keep the items tied with the last one", () => {
  expect(shown("top", 1)).toEqual(["b"]);
  expect(shown("top", 2)).toEqual(["a", "b", "c", "e"]);
  expect(shown("bottom", 1)).toEqual(["d"]);
  expect(shown("bottom", 3)).toEqual(["a", "c", "d", "e"]);
  expect(shown("top", 0)).toEqual([]);
});
