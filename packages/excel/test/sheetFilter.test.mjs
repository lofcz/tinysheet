// The AutoFilter of a sheet and the filters of tables in xlsx.
import test from "node:test";
import assert from "node:assert/strict";
import { exportToXlsx } from "../dist/index.js";
import { importXlsx, patchZip, zipText } from "./helpers.mjs";

const SHEET1 = "xl/worksheets/sheet1.xml";
const TABLE1 = "xl/tables/table1.xml";

const rows = [
  ["Name", "Count", "Day"],
  ["ann", 1, 45293], // 2024-01-02
  ["bob", 2, 45325.5], // 2024-02-03 12:00
  ["", 3, 45326],
  ["cyd", 4, 45327],
];
const celldata = rows.flatMap((row, r) =>
  row.flatMap((v, c) => {
    if (v === "") return [];
    const date = r > 0 && c === 2;
    return [
      {
        r,
        c,
        v: {
          v,
          m: date ? `day ${v}` : String(v),
          ct: {
            fa: date ? "yyyy-mm-dd" : "General",
            t: date ? "d" : typeof v === "number" ? "n" : "g",
          },
        },
      },
    ];
  })
);
const state = (cindex, caljs, hidden) => ({
  caljs,
  rowhidden: Object.fromEntries(hidden.map((r) => [r, 0])),
  optionstate: true,
  str: 0,
  edr: 4,
  cindex,
  stc: 0,
  edc: 2,
});
const filtered = {
  name: "S 1",
  celldata,
  config: { rowhidden: { 1: 0, 3: 0, 4: 0 } },
  filter_select: { row: [0, 4], column: [0, 2] },
  filter: {
    0: state(0, { type: "values" }, [1, 3]),
    1: state(1, { type: "top10", count: 2 }, [1]),
    2: state(2, { type: "values" }, [4]),
  },
};
const autoFilter = (xml) => /<autoFilter .*?<\/autoFilter>/s.exec(xml)?.[0];

test("a sheet's filter is written and comes back", async () => {
  const bytes = await exportToXlsx([filtered]);
  const xml = await zipText(bytes, SHEET1);
  assert.equal(
    autoFilter(xml),
    '<autoFilter ref="A1:C5">' +
      '<filterColumn colId="0"><filters><filter val="bob"/><filter val="cyd"/></filters></filterColumn>' +
      '<filterColumn colId="1"><top10 val="2"/></filterColumn>' +
      '<filterColumn colId="2"><filters>' +
      '<dateGroupItem year="2024" month="1" day="2" dateTimeGrouping="day"/>' +
      '<dateGroupItem year="2024" month="2" day="3" hour="12" minute="0" second="0" dateTimeGrouping="second"/>' +
      '<dateGroupItem year="2024" month="2" day="4" dateTimeGrouping="day"/>' +
      "</filters></filterColumn></autoFilter>"
  );
  assert.ok(xml.indexOf("</sheetData>") < xml.indexOf("<autoFilter"));
  assert.match(xml, /<sheetPr filterMode="1"\/>/);
  assert.match(
    await zipText(bytes, "xl/workbook.xml"),
    /name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">'S 1'!\$A\$1:\$C\$5</
  );
  const [sheet] = (await importXlsx(bytes)).sheets;
  assert.deepEqual(sheet.filter_select, filtered.filter_select);
  assert.deepEqual(sheet.filter[0], {
    ...filtered.filter[0],
    caljs: { type: "values", hidden: ["ann", ""] },
  });
  assert.deepEqual(sheet.filter[1].caljs, { type: "top10", count: 2 });
  assert.deepEqual(sheet.filter[2].rowhidden, { 4: 0 });
  assert.equal(sheet._sourceFilter, undefined);
});

test("filter buttons without criteria stay", async () => {
  const bytes = await exportToXlsx([{ ...filtered, filter: {}, config: {} }]);
  const xml = await zipText(bytes, SHEET1);
  assert.match(xml, /<autoFilter ref="A1:C5"\/>/);
  assert.doesNotMatch(xml, /filterMode/);
  const [sheet] = (await importXlsx(bytes)).sheets;
  assert.deepEqual(sheet.filter_select, filtered.filter_select);
  assert.equal(sheet.filter, undefined);
});

const table = {
  name: "Table1",
  range: { row: [0, 4], column: [0, 2] },
  columns: rows[0].map((name) => ({ name })),
};
const edited = async (source, change) => {
  const imported = await importXlsx(source);
  const sheets = imported.sheets.map((s) => ({ ...s, celldata: s.celldata }));
  change(sheets[0]);
  return exportToXlsx(sheets, { preservation: imported.preservation });
};

test("a preserved workbook keeps the filters ts-xlsx does not model", async () => {
  const source = await exportToXlsx([
    filtered,
    {
      name: "T",
      celldata,
      tables: [
        {
          ...table,
          filters: { 1: { condition: { type: "average" }, rowhidden: {} } },
        },
      ],
    },
  ]);
  const kept = await edited(source, (sheet) => {
    sheet.name = "Renamed";
  });
  assert.equal(
    autoFilter(await zipText(kept, SHEET1)),
    autoFilter(await zipText(source, SHEET1))
  );
  assert.match(await zipText(kept, SHEET1), /filterMode="1"/);
  assert.match(
    await zipText(kept, TABLE1),
    /<dynamicFilter type="aboveAverage"/
  );

  const cleared = await edited(source, (sheet) => {
    delete sheet.filter;
    delete sheet.filter_select;
  });
  assert.doesNotMatch(
    await zipText(cleared, SHEET1),
    /<autoFilter|filterMode="1"/
  );
  assert.match(await zipText(cleared, TABLE1), /<dynamicFilter/);
});

test("a colour filter of the source survives edits elsewhere", async () => {
  const color =
    '<filterColumn colId="0"><colorFilter dxfId="0"/></filterColumn>';
  const source = await patchZip(
    await exportToXlsx([{ name: "T", celldata, tables: [table] }]),
    {
      [TABLE1]: (xml) =>
        xml.replace(
          /<autoFilter ref="A1:C5"\/>/,
          `<autoFilter ref="A1:C5">${color}</autoFilter>`
        ),
      "xl/styles.xml": (xml) =>
        xml.replace(
          /<dxfs[^>]*\/>|(?=<tableStyles)/,
          '<dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill></dxf></dxfs>'
        ),
    }
  );
  assert.match(await zipText(source, "xl/styles.xml"), /<dxf>/);
  const kept = await edited(source, (sheet) => {
    sheet.celldata[0].v = { v: "Name", m: "Name", bl: 1 };
  });
  assert.ok((await zipText(kept, TABLE1)).includes(color));
});
