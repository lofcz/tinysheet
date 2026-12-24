import test from "node:test";
import assert from "node:assert/strict";
import { createRequire } from "node:module";
import { exportToXlsx } from "../dist/index.js";
import { importXlsx } from "./helpers.mjs";

const require = createRequire(import.meta.url);

test("notes saved as editor markup export as text", async () => {
  const { JSDOM } = createRequire(require.resolve("jest-environment-jsdom"))(
    "jsdom"
  );
  const { window } = new JSDOM("");
  globalThis.DOMParser = window.DOMParser;
  try {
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
  } finally {
    delete globalThis.DOMParser;
    window.close();
  }
});
