import test from "node:test";
import assert from "node:assert/strict";
import * as core from "@lofcz/tinysheet-core";
import { applyExcelImportHydration } from "../dist/index.js";

test("chart pictures read quoted sheets and whole-grid references", () => {
  const context = core.defaultContext({ current: null });
  const grid = (rows) =>
    rows.map((row) => row.map((v) => ({ v, m: String(v) })));
  const spec = (title, sheetRef) => ({
    type: "bar",
    width: 300,
    height: 200,
    title,
    series: [
      {
        mode: "category",
        categoryRef: `${sheetRef}!$A$1:$A$2`,
        valueRef: `${sheetRef}!$B$1:$B$2`,
      },
    ],
  });
  context.luckysheetfile = [
    {
      id: "1",
      name: "Main",
      status: 1,
      data: grid([
        ["wrong", 1],
        ["wrong", 1],
      ]),
      images: [
        { id: "a", src: "", chartSpec: spec("quoted", "'It''s $'") },
        {
          id: "b",
          src: "",
          chartSpec: {
            ...spec("all", "Main"),
            series: [
              {
                mode: "category",
                categoryRef: "Main!A1:XFD1048576",
                valueRef: "Main!A1:XFD1048576",
              },
            ],
          },
        },
      ],
    },
    {
      id: "2",
      name: "It's $",
      data: grid([
        ["north", 3],
        ["south", 5],
      ]),
    },
  ];
  context.currentSheetId = "1";
  const started = Date.now();
  applyExcelImportHydration(context, { sheets: [], sizing: [] });
  assert.ok(Date.now() - started < 5000);
  const svg = decodeURIComponent(context.luckysheetfile[0].images[0].src);
  assert.match(svg, /north/);
  assert.doesNotMatch(svg, /wrong/);
});
