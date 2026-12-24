import { makeContext, input, value, cell } from "../formula/helpers";
import { saveDefinedName, getDefinedNames } from "../../src/modules/names";

const define = (ctx, name, refersTo, scope = null) =>
  expect(saveDefinedName(ctx, { name, refersTo, scope })).toBeNull();
const rename = (ctx, from, to, scope = null, toScope = scope) => {
  const { refersTo } = getDefinedNames(ctx).find(
    (d) => d.name === from && d.scope === scope
  );
  return saveDefinedName(
    ctx,
    { name: to, refersTo, scope: toScope },
    { name: from, scope }
  );
};
const refersTo = (ctx, name, scope = null) =>
  getDefinedNames(ctx).find((d) => d.name === name && d.scope === scope)
    ?.refersTo;

describe("formulas follow a renamed name", () => {
  it.each([
    ["=alpha*2", "=beta*2"],
    ["=ALPHA+alphabet", "=beta+alphabet"],
    ['="alpha "&alpha', '="alpha "&beta'],
    ["=LET(alpha,1,alpha)+alpha", "=LET(alpha,1,alpha)+beta"],
    ["=LAMBDA(alpha,alpha+1)(3)", "=LAMBDA(alpha,alpha+1)(3)"],
    ["='My Sheet'!alpha", "='My Sheet'!beta"],
    ["=Sheet1!alpha+1", "=Sheet1!beta+1"],
    ["=Other!alpha", "=Other!alpha"],
    ["=T1[alpha]+alpha", "=T1[alpha]+beta"],
    ["=LET(beta,1,alpha+beta)", "=LET(beta,1,Sheet1!beta+beta)"],
    ["=SUM(alpha:$C$3)", "=SUM(beta:$C$3)"],
  ])("%s", (before, after) => {
    const ctx = makeContext();
    define(ctx, "alpha", "=Sheet1!$A$1");
    ctx.luckysheetfile[1].data[4][4] = { f: before };
    expect(rename(ctx, "alpha", "beta")).toBeNull();
    expect(ctx.luckysheetfile[1].data[4][4].f).toBe(after);
  });

  it("and keep their results", () => {
    const ctx = makeContext();
    input(ctx, "A1", "5");
    define(ctx, "alpha", "=Sheet1!$A$1");
    input(ctx, "B1", "=alpha*2");
    rename(ctx, "alpha", "beta");
    expect(value(ctx, "B1")).toBe(10);
    input(ctx, "A1", "7");
    expect(value(ctx, "B1")).toBe(14);
  });

  it("on sheets that are not loaded, in rules, names and reports", () => {
    const ctx = makeContext();
    define(ctx, "alpha", "=Sheet1!$A$1:$A$3");
    define(ctx, "twice", "=SUM(alpha)*2");
    const [first, second] = ctx.luckysheetfile;
    delete second.data;
    second.celldata = [{ r: 0, c: 0, v: { f: "=SUM(alpha)", v: 0 } }];
    first.dataVerification = {
      "0_1": { type: "dropdown", value1: "=alpha", value2: "" },
      "0_2": { type: "dropdown", value1: "alpha", value2: "" },
      "0_3": { type: "dropdown", value1: "alpha,other", value2: "" },
    };
    first.luckysheet_conditionformat_save = [
      { type: "default", conditionValue: ["=A1>SUM(alpha)", "alpha"] },
    ];
    first.pivotTables = [{ id: "p", source: { table: "Alpha" } }];
    rename(ctx, "alpha", "beta");
    expect(second.celldata[0].v.f).toBe("=SUM(beta)");
    expect(refersTo(ctx, "twice")).toBe("=SUM(beta)*2");
    expect(
      Object.values(first.dataVerification).map((item) => item.value1)
    ).toEqual(["=beta", "beta", "alpha,other"]);
    expect(first.luckysheet_conditionformat_save[0].conditionValue).toEqual([
      "=A1>SUM(beta)",
      "alpha",
    ]);
    expect(first.pivotTables[0].source.table).toBe("beta");
  });

  it("only where the name is this one", () => {
    const ctx = makeContext();
    define(ctx, "alpha", "=1");
    define(ctx, "alpha", "=2", "id_2");
    input(ctx, "A1", "=alpha+'My Sheet'!alpha", "id_1");
    input(ctx, "A1", "=alpha+Sheet1!alpha", "id_2");
    rename(ctx, "alpha", "beta", "id_2");
    expect(cell(ctx, "A1").f).toBe("=alpha+'My Sheet'!beta");
    expect(cell(ctx, "A1", "id_2").f).toBe("=beta+Sheet1!alpha");
    expect(value(ctx, "A1")).toBe(3);
    expect(value(ctx, "A1", "id_2")).toBe(3);
  });

  it("past a name of the sheet that is called the same", () => {
    const ctx = makeContext();
    define(ctx, "alpha", "=1");
    define(ctx, "beta", "=20", "id_2");
    input(ctx, "A1", "=alpha+beta", "id_2");
    rename(ctx, "alpha", "beta");
    expect(cell(ctx, "A1", "id_2").f).toBe("=Sheet1!beta+beta");
    expect(value(ctx, "A1", "id_2")).toBe(21);
  });

  it("to another scope", () => {
    const ctx = makeContext();
    define(ctx, "alpha", "=5");
    input(ctx, "A1", "=alpha", "id_1");
    input(ctx, "A1", "=alpha", "id_2");
    rename(ctx, "alpha", "alpha", null, "id_2");
    expect(cell(ctx, "A1").f).toBe("='My Sheet'!alpha");
    expect(cell(ctx, "A1", "id_2").f).toBe("=alpha");
    expect([value(ctx, "A1"), value(ctx, "A1", "id_2")]).toEqual([5, 5]);
  });

  it("a LAMBDA name is renamed where it is called", () => {
    const ctx = makeContext();
    define(ctx, "double", "=LAMBDA(x,x*2)");
    input(ctx, "A1", "=double(4)", "id_1");
    rename(ctx, "double", "twice");
    expect(cell(ctx, "A1").f).toBe("=twice(4)");
    expect(value(ctx, "A1")).toBe(8);
  });
});

it("a scope whose sheet is gone keeps the name", () => {
  const ctx = makeContext();
  define(ctx, "alpha", "=5");
  expect(rename(ctx, "alpha", "alpha", null, "gone")).toBe("emptyDefinition");
  expect(refersTo(ctx, "alpha")).toBe("=5");
});
