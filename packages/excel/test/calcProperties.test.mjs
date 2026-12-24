// Workbook calculation options (core calculation.ts) <-> xlsx <calcPr>.
import test from "node:test";
import assert from "node:assert/strict";
import { Workbook } from "@lofcz/ts-xlsx";
import {
  xlsxBytes,
  importXlsx,
  patchZip,
  roundTrip,
  zipText,
} from "./helpers.mjs";

function sheet(name, extra = {}) {
  return {
    name,
    order: 0,
    celldata: [{ r: 0, c: 0, v: { v: 1, m: "1", f: "=1" } }],
    ...extra,
  };
}

test("manual mode and iterative calculation survive export -> import", async () => {
  const calcSettings = {
    mode: "manual",
    iterate: true,
    maxIterations: 50,
    maxChange: 0.0001,
    fullCalcOnLoad: true,
  };
  const { bytes, result } = await roundTrip([
    sheet("One", { calcSettings }),
    sheet("Two", { order: 1 }),
  ]);
  const xml = await zipText(bytes, "xl/workbook.xml");
  const calcPr = /<calcPr\b[^>]*>/.exec(xml)[0];
  assert.match(calcPr, /calcMode="manual"/);
  assert.match(calcPr, /iterate="1"/);
  assert.match(calcPr, /iterateCount="50"/);
  assert.match(calcPr, /iterateDelta="0.0001"/);
  assert.match(calcPr, /fullCalcOnLoad="1"/);
  assert.equal((xml.match(/<calcPr\b/g) || []).length, 1);
  // every imported sheet carries the options
  result.sheets.forEach((s) => assert.deepEqual(s.calcSettings, calcSettings));
});

test("default options write a plain calcPr and import as nothing", async () => {
  const { bytes, result } = await roundTrip([
    sheet("Plain", { calcSettings: { mode: "auto" } }),
  ]);
  const calcPr = /<calcPr\b[^>]*>/.exec(
    await zipText(bytes, "xl/workbook.xml")
  )[0];
  assert.doesNotMatch(calcPr, /calcMode|iterate/);
  assert.equal(result.sheets[0].calcSettings, undefined);
});

test("calcPr written by other applications is read", async () => {
  const wb = new Workbook();
  wb.addWorksheet("S").getCell("A1").value = 1;
  const bytes = await patchZip(await xlsxBytes(wb), {
    "xl/workbook.xml": (xml) =>
      xml
        .replace(/<calcPr\b[^>]*\/>/, "")
        .replace(
          "</workbook>",
          '<calcPr calcId="191029" calcMode="autoNoTable" iterate="true"/></workbook>'
        ),
  });
  const result = await importXlsx(bytes);
  assert.deepEqual(result.sheets[0].calcSettings, {
    mode: "autoNoTable",
    iterate: true,
  });
});

test("calcPr stands before the later children of the workbook part", async () => {
  const { bytes, result } = await roundTrip([
    sheet("S", {
      calcSettings: { mode: "manual" },
      definedNames: [{ name: "N", refersTo: "=S!$A$1" }],
      tables: [
        {
          name: "T",
          range: { row: [2, 4], column: [0, 0] },
          headerRow: true,
          columns: [{ name: "a" }],
          slicers: [{ name: "a", column: "a", caption: "a", r: 0, c: 3 }],
        },
      ],
    }),
  ]);
  const xml = await zipText(bytes, "xl/workbook.xml");
  const at = ["</definedNames>", "<calcPr", "<extLst"].map((s) =>
    xml.indexOf(s)
  );
  assert.ok(at[0] > 0 && at[0] < at[1] && at[1] < at[2], xml);
  assert.equal(result.sheets[0].calcSettings.mode, "manual");
});
