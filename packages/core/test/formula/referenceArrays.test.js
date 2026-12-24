import { cell, input, makeContext, value } from "./helpers";

// The expected values were recorded in Excel 16 by XLibur
// (github.com/XLibur/XLibur, FormulaConformance, issues 1267, 1298, 1323,
// 1340, 1341, 1363 and 1372).

function sheet() {
  const ctx = makeContext();
  [1, 2, 3, 4, 5].forEach((v, i) => {
    input(ctx, `A${i + 1}`, String(v));
    input(ctx, `B${i + 1}`, String(v * 10));
  });
  return ctx;
}

function results(ctx, formulas) {
  return Object.fromEntries(
    Object.keys(formulas).map((formula) => {
      input(ctx, "F7", `=${formula}`);
      return [formula, value(ctx, "F7")];
    })
  );
}

function expectResults(formulas, ctx = sheet()) {
  expect(results(ctx, formulas)).toEqual(formulas);
}

test("SUBTOTAL, SUMIF and N read every range of OFFSET and INDIRECT", () => {
  expectResults({
    "SUMPRODUCT(SUBTOTAL(9,OFFSET(A1,{0;1;2},0,1,2)))": 66,
    'SUM(SUMIF(OFFSET(A1,{0;1;2},0,1,2),">5"))': 60,
    'SUM(SUBTOTAL(9,INDIRECT({"A1:A3";"B1:B3"})))': 66,
    'SUM(SUBTOTAL({9;2},INDIRECT({"A1:A3";"B1:B3"})))': 9,
    'SUM(COUNTIF(INDIRECT("\'"&{"Sheet1";"My Sheet"}&"\'!A1:A3"),">1"))': 2,
    "SUM(N(OFFSET(A1,{0,1,2},0)))": 6,
    "SUMPRODUCT(N(OFFSET(A1,ROW(A1:A3)-1,1)))": 60,
    'SUMPRODUCT(SUBTOTAL(9,OFFSET(INDIRECT({"A1","B1"}),1,0)))': 22,
    'SUM(ISREF(INDIRECT({"A1";"B2"}))+0)': 0,
  });
});

test("a formula over an array of references follows their cells", () => {
  const ctx = sheet();
  input(ctx, "D7", "=SUM(SUBTOTAL(9,OFFSET(A1,{0;3},0,2,1)))");
  expect(value(ctx, "D7")).toBe(12);
  input(ctx, "A5", "10");
  expect(value(ctx, "D7")).toBe(17);
});

test("OFFSET with sizes that are fractions, blank or beyond the grid", () => {
  expectResults({
    "SUM(OFFSET(A3,0,0,0.5,1))": 5,
    "SUM(OFFSET(A3,0,0,-0.5,1))": 7,
    "SUM(OFFSET(B3,0,0,1,0.5))": 33,
    "SUM(OFFSET(A3,0,0,-2,1))": 5,
    "SUM(OFFSET(A1,0,0,,2))": 11,
    "SUM(OFFSET(A1,0,0,H1,1))": "#REF!",
    "SUM(OFFSET(A:A,1,0))": "#REF!",
    "SUM(OFFSET(A:A,0,1))": 150,
  });
});

test("SUBTOTAL takes references only and calculates like SUM", () => {
  const ctx = sheet();
  input(ctx, "D1", "2");
  input(ctx, "E1", "=-2+1.6E-15");
  expectResults(
    {
      "SUBTOTAL(9,D1:E1)": 0,
      "SUBTOTAL(9,LET(r,{1},r))": "#VALUE!",
      "SUBTOTAL(9,A1,5)": "#VALUE!",
      "SUBTOTAL(9,TAKE(A1:B5,2))": 33,
      "SUBTOTAL(7,A1:A5)": Math.sqrt(2.5),
    },
    ctx
  );
});

test("CELL and ISFORMULA over unions", () => {
  const ctx = sheet();
  input(ctx, "D1", "=1/0");
  input(ctx, "D2", '="x"');
  expectResults(
    {
      'CELL("address",(A1,B2:B3))': "$A$1,$B$2",
      'CELL("row",(B2,A1))': 2,
      'CELL("address",XLOOKUP(20,B1:B5,A1:A5))': "$A$2",
      'CELL("contents",D1)': "#DIV/0!",
      'LEN(CELL("prefix",D2))': 0,
      'COLUMNS(CELL("width",A1))': 2,
      'INDEX(CELL("width",A1),2)': true,
      "ISFORMULA((D1,A1))": true,
      "ISFORMULA((A1,D1))": false,
      "ISFORMULA(TAKE(D1:D2,1))": true,
      "ISFORMULA(F7)": true,
    },
    ctx
  );
});

test("a missing value is no reference, a blank name is 0", () => {
  expectResults({
    "ROW(IF(TRUE,,1))": "#VALUE!",
    "LET(a,,COLUMN(a))": "#VALUE!",
    "ROW()": 7,
    'HYPERLINK("a",H1)&"x"': "0x",
    'HYPERLINK("a")&"x"': "ax",
  });
});

test("a single result of an array function is no spill", () => {
  const ctx = sheet();
  input(ctx, "D1", "=TAKE(A1:A5,-1)");
  expect(value(ctx, "D1")).toBe(5);
  expect(cell(ctx, "D1").spill).toBeUndefined();
});
