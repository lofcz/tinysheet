import test from "node:test";
import assert from "node:assert/strict";
import { parseCsvText, sheetToCsv } from "../dist/index.js";

test("an unloaded sheet and an empty delimiter are read as CSV", () => {
  assert.equal(
    sheetToCsv({ data: [], celldata: [{ r: 0, c: 0, v: { v: "x", m: "x" } }] }),
    "x\r\n"
  );
  assert.deepEqual(parseCsvText("a,b\nc", ""), [["a,b"], ["c"]]);
});
