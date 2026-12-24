import test from "node:test";
import assert from "node:assert/strict";
import { exportToXlsx } from "../dist/index.js";
import { importXlsx, patchZip } from "./helpers.mjs";

test("a formula with many structured references imports without delay", async () => {
  const bytes = await exportToXlsx([
    {
      name: "S",
      celldata: [{ r: 0, c: 0, v: { v: "a", m: "a" } }],
      tables: [
        {
          name: "T",
          range: { row: [0, 3], column: [0, 0] },
          headerRow: true,
          columns: [{ name: "a", calculatedFormula: "=1" }],
        },
      ],
    },
  ]);
  const hostile = await patchZip(bytes, {
    "xl/tables/table1.xml": (xml) =>
      xml.replace(
        /<calculatedColumnFormula>[^<]*/,
        `<calculatedColumnFormula>${"T[a]+".repeat(180000)}1`
      ),
  });
  const start = performance.now();
  const { sheets } = await importXlsx(hostile);
  const elapsed = performance.now() - start;
  assert.match(
    sheets[0].tables[0].columns[0].calculatedFormula,
    /\[a\]\+\[a\]/
  );
  assert.ok(elapsed < 5000, `took ${Math.round(elapsed)} ms`);
});
