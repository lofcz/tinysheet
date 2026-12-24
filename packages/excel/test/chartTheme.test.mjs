// Charts take the scheme colours of the workbook's own theme.
import assert from "node:assert/strict";
import { test } from "node:test";
import JSZip from "jszip";
import { exportToXlsx } from "../dist/index.js";
import { importXlsx } from "./helpers.mjs";

const range = { sheetId: "1", row: [0, 1], column: [0, 0] };
const box = { left: 0, top: 0, width: 400, height: 300 };
const chart = (id, type, extra) => ({
  id,
  type,
  series: [{ name: "s", values: range, color: "#123456" }],
  ...box,
  ...extra,
});

async function workbook(theme) {
  const bytes = await exportToXlsx([
    {
      name: "S",
      id: "1",
      data: [[{ v: 1, m: "1" }], [{ v: 2, m: "2" }]],
      charts: [
        chart("a", "column", {
          shapes: [
            {
              id: "r",
              prst: "rect",
              x: 0.1,
              y: 0.1,
              w: 0.2,
              h: 0.2,
              fill: { color: "#123456" },
              line: null,
            },
          ],
        }),
        chart("b", "funnel"),
      ],
    },
  ]);
  const zip = await JSZip.loadAsync(bytes);
  let replaced = 0;
  for (const name of Object.keys(zip.files)) {
    if (!/^xl\/(charts|drawings)\/[^/]+\.xml$/.test(name)) continue;
    const xml = await zip.file(name).async("string");
    zip.file(
      name,
      xml.replace(/<a:srgbClr val="123456"\/>/g, () => {
        replaced += 1;
        return '<a:schemeClr val="accent1"/>';
      })
    );
  }
  assert.ok(replaced >= 3);
  zip.remove("xl/theme/theme1.xml");
  if (theme) zip.file("xl/theme/theme1.xml", theme);
  const { sheets } = await importXlsx(
    await zip.generateAsync({ type: "nodebuffer" })
  );
  assert.equal("themeColors" in sheets[0], false);
  const { charts } = sheets[0];
  const column = charts.find((c) => c.type === "column");
  const funnel = charts.find((c) => c.type === "funnel");
  return [
    column.series[0].color,
    funnel.series[0].color,
    column.shapes[0].fill.color,
  ];
}

test("series, chartex series and shapes in a chart use the theme", async () => {
  const theme =
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="x"><a:accent1><a:srgbClr val="C00000"/></a:accent1></a:clrScheme></a:themeElements></a:theme>';
  assert.deepEqual(await workbook(theme), ["#C00000", "#C00000", "#C00000"]);
});

test("without a theme part they use the Office theme", async () => {
  assert.deepEqual(await workbook(), ["#4472C4", "#4472C4", "#4472C4"]);
});
