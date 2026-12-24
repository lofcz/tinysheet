import assert from "node:assert/strict";
import test from "node:test";
import { exportToXlsx } from "../dist/index.js";
import { importXlsx, zipText } from "./helpers.mjs";

const rule = (conditionName, more) => ({
  type: "default",
  conditionName,
  conditionValue: [],
  cellrange: [{ row: [0, 3], column: [0, 0] }],
  format: { cellColor: "#ff0000" },
  ...more,
});

test("average rules are written as Excel's own and read back", async () => {
  const rules = [
    rule("aboveAverage"),
    rule("belowAverage", { equalAverage: true }),
    rule("aboveAverage", { stdDev: 2 }),
    rule("belowAverage", { stdDev: 1 }),
  ];
  const bytes = await exportToXlsx([
    {
      name: "Sheet1",
      id: "s1",
      celldata: [1, 1.2, 4.8, 5].map((v, r) => ({
        r,
        c: 0,
        v: { v, m: `${v}`, ct: { fa: "General", t: "n" } },
      })),
      luckysheet_conditionformat_save: rules,
    },
  ]);
  const xml = await zipText(bytes, "xl/worksheets/sheet1.xml");
  const written = [...xml.matchAll(/<cfRule [^>]*type="aboveAverage"[^>]*>/g)]
    .map(([tag]) => tag)
    .join();
  assert.equal(written.split('aboveAverage"').length - 1, 4);
  assert.match(written, /stdDev="2"/);
  assert.match(
    written,
    /aboveAverage="0"[^>]*stdDev="1"|stdDev="1"[^>]*aboveAverage="0"/
  );
  assert.match(written, /equalAverage="1"/);
  assert.doesNotMatch(xml, /STDEV/);

  const { sheets } = await importXlsx(bytes);
  assert.deepEqual(
    sheets[0].luckysheet_conditionformat_save.map((r) => [
      r.conditionName,
      !!r.equalAverage,
      r.stdDev ?? 0,
    ]),
    rules.map((r) => [r.conditionName, !!r.equalAverage, r.stdDev ?? 0])
  );
});
