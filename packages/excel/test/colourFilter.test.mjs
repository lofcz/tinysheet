import assert from "node:assert/strict";
import test from "node:test";
import { exportToXlsx } from "../dist/index.js";
import { importXlsx, zipText } from "./helpers.mjs";

const cell = (r, v, bg) => ({ r, c: 0, v: { v, m: v, bg } });
const celldata = [
  cell(0, "Name"),
  cell(1, "Ann", "#ff0000"),
  cell(2, "Bob"),
  cell(3, "Eve", "#ff0000"),
];
const condition = { type: "cellColor", colors: ["#ff0000"] };
const rowhidden = { 2: 0 };
const range = { row: [0, 3], column: [0, 0] };

test("rows a colour filter hides stay filtered in the file", async () => {
  const bytes = await exportToXlsx([
    {
      name: "S",
      celldata,
      config: { rowhidden },
      filter_select: range,
      filter: { 0: { caljs: condition, rowhidden, cindex: 0, stc: 0 } },
    },
    {
      name: "T",
      celldata,
      config: { rowhidden },
      tables: [
        {
          id: "t",
          name: "Table1",
          range,
          headerRow: true,
          totalsRow: false,
          columns: [{ name: "Name" }],
          filters: { 0: { condition, rowhidden } },
        },
      ],
    },
  ]);
  const filters =
    /<filters><filter val="Ann"\/><filter val="Eve"\/><\/filters>/;
  assert.match(await zipText(bytes, "xl/worksheets/sheet1.xml"), filters);
  assert.match(await zipText(bytes, "xl/tables/table1.xml"), filters);
  const { sheets } = await importXlsx(bytes);
  assert.deepEqual(sheets[0].filter[0].caljs, {
    type: "values",
    hidden: ["Bob"],
  });
});
