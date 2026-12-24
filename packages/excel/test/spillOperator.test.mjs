// A1# is stored as _xlfn.ANCHORARRAY(A1) ([MS-XLSX] 2.2.2, future functions).
import test from "node:test";
import assert from "node:assert/strict";
import { fromExcelFormula, toExcelFormula } from "../dist/index.js";

const FORMULAS = {
  "Sheet1!A1#": "_xlfn.ANCHORARRAY(Sheet1!A1)",
  "A1#/B2": "_xlfn.ANCHORARRAY(A1)/B2",
  "SUM(H1:H1#)": "SUM(H1:_xlfn.ANCHORARRAY(H1))",
  "corner#": "_xlfn.ANCHORARRAY(corner)",
  "SUM(OFFSET(A1,(1),0)#,2)": "SUM(_xlfn.ANCHORARRAY(OFFSET(A1,(1),0)),2)",
  "INDEX(A1#,1)#": "_xlfn.ANCHORARRAY(INDEX(_xlfn.ANCHORARRAY(A1),1))",
  "(A1:B2)#": "_xlfn.ANCHORARRAY(A1:B2)",
  "@A1#": "_xlfn.SINGLE(_xlfn.ANCHORARRAY(A1))",
};

test("the spill operator after references, names and calls", () => {
  Object.entries(FORMULAS).forEach(([shown, stored]) => {
    assert.equal(toExcelFormula(`=${shown}`).formula, stored);
    assert.equal(fromExcelFormula(stored), `=${shown}`);
  });
  assert.equal(toExcelFormula("=(A1)#").formula, "_xlfn.ANCHORARRAY(A1)");
});
