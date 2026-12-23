import { column, makeContext, marked, range, rules } from "./helpers";

test.each([
  ["textContains", "a?e", ["A1", "A3"]],
  ["textContains", "A*E", ["A1", "A2", "A3"]],
  ["textContains", "a~*e", ["A3"]],
  ["textNotContains", "a?e", ["A2", "A4", "A5"]],
  ["textBeginsWith", "a*", ["A3"]],
])("conditional format %s %p", (conditionName, text, cells) => {
  // containsText is SEARCH(), beginsWith is LEFT() (ECMA-376, ST_CfType)
  const ctx = makeContext();
  column(ctx, "A1", ["ape", "apple", "a*e", "banana"]);
  rules(ctx, [
    {
      type: "default",
      cellrange: range("A1:A5"),
      format: { cellColor: "#ff0000" },
      conditionName,
      conditionValue: [text],
    },
  ]);
  expect(marked(ctx)).toEqual(cells);
});
