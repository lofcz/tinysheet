import test from "node:test";
import assert from "node:assert/strict";
import { exportToXlsx } from "../dist/index.js";
import { importXlsx } from "./helpers.mjs";

test("notes saved as editor markup export as text", async () => {
  const notes = ["one<br>two &amp; three<div>four</div>", "1 < 2", "<br>"];
  const bytes = await exportToXlsx([
    {
      name: "S",
      celldata: notes.map((value, r) => ({
        r,
        c: 0,
        v: { v: r, m: String(r), ps: { value } },
      })),
    },
  ]);
  const cells = (await importXlsx(bytes)).sheets[0].celldata;
  assert.deepEqual(
    cells.map((cell) => cell.v.ps?.value),
    ["one\ntwo & three\nfour", "1 < 2", undefined]
  );
});
