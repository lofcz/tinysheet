import { input, makeContext, value } from "../formula/helpers";
import {
  createNamesFromSelection,
  expandFormulaNames,
  getDefinedNames,
  saveDefinedName,
} from "../../src/modules/names";

/** Names n_0..n_levels, each using the one before twice. */
function doubling(ctx, levels) {
  const names = [{ name: "n_0", refersTo: "=1" }];
  for (let i = 1; i <= levels; i += 1) {
    names.push({ name: `n_${i}`, refersTo: `=n_${i - 1}+n_${i - 1}` });
  }
  ctx.luckysheetfile[0].definedNames = names;
}

test("names using each other are expanded up to a limit", () => {
  const ctx = makeContext();
  doubling(ctx, 30);
  input(ctx, "A1", "=n_10");
  expect(value(ctx, "A1")).toBe(1024);
  const start = Date.now();
  expect(expandFormulaNames(ctx, "n_30+1", "id_1")).toBe("#NAME?");
  input(ctx, "A2", "=n_30");
  expect(value(ctx, "A2")).toBe("#NAME?");
  expect(Date.now() - start).toBeLessThan(5000);
});

test("a LET variable hides a name only inside its LET", () => {
  const ctx = makeContext();
  saveDefinedName(ctx, { name: "rate", refersTo: "=10" });
  input(ctx, "A1", "=LET(rate,2,rate*rate)+rate");
  expect(value(ctx, "A1")).toBe(14);
  input(ctx, "A2", "=LET(a,1,rate,LET(rate,3,rate)+a,rate)+rate");
  expect(value(ctx, "A2")).toBe(14);
});

test("names are created from a long column in linear time", () => {
  const rows = 20000;
  const ctx = makeContext({ rows, cols: 2 });
  const [sheet] = ctx.luckysheetfile;
  for (let r = 0; r < rows; r += 1) {
    sheet.data[r][0] = { v: `item_${r}`, m: `item_${r}` };
  }
  sheet.definedNames = [
    { name: "ITEM_5", refersTo: "=1" },
    { name: "item_6", refersTo: "=2", local: true },
  ];
  const start = Date.now();
  const created = createNamesFromSelection(
    ctx,
    { sheetId: "id_1", row: [0, rows - 1], column: [0, 1] },
    { left: true }
  );
  expect(Date.now() - start).toBeLessThan(5000);
  expect(created).toHaveLength(rows);
  const names = getDefinedNames(ctx);
  expect(names).toHaveLength(rows + 1);
  expect(names.find((n) => n.name === "item_5").refersTo).toBe("=Sheet1!$B$6");
  expect(names.filter((n) => n.name === "item_6")).toHaveLength(2);
});
