// Icon and colour filters, and filter columns without a button.
import test from "node:test";
import assert from "node:assert/strict";
import { exportToXlsx } from "../dist/index.js";
import { importXlsx, patchZip, zipText } from "./helpers.mjs";

const SHEET1 = "xl/worksheets/sheet1.xml";
const TABLE1 = "xl/tables/table1.xml";

const number = (v) => ({ v, m: String(v), ct: { fa: "General", t: "n" } });
const head = (v) => ({ v, m: v, ct: { fa: "General", t: "g" } });
const celldata = [
  { r: 0, c: 0, v: head("Region") },
  { r: 0, c: 1, v: head("Sales") },
  ...[1, 2, 3, 4].flatMap((v, i) => [
    { r: i + 1, c: 0, v: head(`r${v}`) },
    { r: i + 1, c: 1, v: number(v) },
  ]),
];
const range = { row: [0, 4], column: [0, 1] };
const rowhidden = { 1: 0, 4: 0 };

/** The same filter of the column Sales as a sheet's and as a table's. */
function sheets(condition, more = {}) {
  const base = { celldata, config: { rowhidden } };
  return [
    {
      ...base,
      name: "S",
      filter_select: { ...range, ...more.select },
      filter: condition && {
        1: {
          caljs: condition,
          rowhidden,
          cindex: 1,
          stc: 0,
          optionstate: true,
        },
      },
    },
    {
      ...base,
      name: "T",
      tables: [
        {
          name: "Table1",
          range,
          headerRow: true,
          totalRow: false,
          columns: [
            { name: "Region", ...more.first },
            { name: "Sales", ...more.second },
          ],
          filters: condition && { 1: { condition, rowhidden } },
        },
      ],
    },
  ];
}
const columnsOf = (xml) =>
  /<autoFilter [^>]*>(.*)<\/autoFilter>/s.exec(xml)?.[1] ?? "";
async function written(book) {
  const bytes = await exportToXlsx(book);
  const parts = await Promise.all(
    [SHEET1, TABLE1].map(async (path) => columnsOf(await zipText(bytes, path)))
  );
  assert.equal(parts[0], parts[1]);
  return { bytes, xml: parts[0], result: await importXlsx(bytes) };
}
const icon = (set, index) => ({ type: "icon", icons: [{ set, index }] });

test("an icon filter is written and comes back", async () => {
  const cases = [
    // as Excel wrote it in ConditionalFormattingSamples.xlsx
    [
      icon("3TrafficLights1", 1),
      '<iconFilter iconSet="3TrafficLights1" iconId="1"/>',
    ],
    [{ type: "icon", icons: [null] }, '<iconFilter iconSet="3Arrows"/>'],
  ];
  for (const [condition, element] of cases) {
    const { xml, result } = await written(sheets(condition));
    assert.equal(xml, `<filterColumn colId="1">${element}</filterColumn>`);
    const [sheet, tableSheet] = result.sheets;
    assert.deepEqual(sheet.filter[1].caljs, condition);
    assert.deepEqual(sheet.filter[1].rowhidden, rowhidden);
    assert.deepEqual(tableSheet.tables[0].filters[1], { condition, rowhidden });
  }
});

test("the icon sets of Excel 2010 are filtered by an extension", async () => {
  const condition = icon("5Boxes", 4);
  const { xml, result } = await written(sheets(condition));
  assert.match(
    xml,
    /<mc:Choice [^>]*Requires="x14"><x14:iconFilter iconSet="5Boxes" iconId="4"\/><\/mc:Choice><mc:Fallback><customFilters>/
  );
  assert.deepEqual(result.sheets[0].filter[1].caljs, condition);
  assert.deepEqual(result.sheets[1].tables[0].filters[1].condition, condition);
});

test("several icons are written as the values they leave", async () => {
  const { xml } = await written(
    sheets({
      type: "icon",
      icons: [null, { set: "3Arrows", index: 1 }],
    })
  );
  assert.equal(
    xml,
    '<filterColumn colId="1"><filters><filter val="2"/><filter val="3"/></filters></filterColumn>'
  );
});

test("an icon there is not leaves the values it left", async () => {
  for (const wrong of [
    icon("9Lives", 0),
    icon("3Arrows", 7),
    icon("toString", 0),
  ])
    assert.match((await written(sheets(wrong))).xml, /<filters>/);
});

test("columns without a filter button are written and come back", async () => {
  const more = {
    select: { hiddenButtons: [0, 1] },
    first: { hiddenButton: true },
    second: { hiddenButton: true },
  };
  const { xml, result } = await written(
    sheets({ type: "top10", count: 2 }, more)
  );
  assert.equal(
    xml,
    '<filterColumn colId="0" hiddenButton="1"/>' +
      '<filterColumn colId="1" hiddenButton="1"><top10 val="2"/></filterColumn>'
  );
  const [sheet, tableSheet] = result.sheets;
  assert.deepEqual(sheet.filter_select, { ...range, hiddenButtons: [0, 1] });
  assert.equal(sheet.filter[1].caljs.type, "top10");
  assert.deepEqual(
    tableSheet.tables[0].columns.map((col) => col.hiddenButton),
    [true, true]
  );

  // no criteria: nothing is filtered
  const plain = await written(sheets(undefined, more));
  assert.doesNotMatch(await zipText(plain.bytes, SHEET1), /filterMode/);
  assert.equal(plain.result.sheets[0].filter, undefined);
});

test("offsets that are no columns are not written", async () => {
  const [sheet] = sheets(undefined, {
    select: { hiddenButtons: [1, 1, -1, 0.5, null, 9] },
  });
  const bytes = await exportToXlsx([sheet]);
  assert.equal(
    columnsOf(await zipText(bytes, SHEET1)),
    '<filterColumn colId="1" hiddenButton="1"/>'
  );
  const broken = { ...sheet, filter_select: { row: [0.5, 4], column: [0, 1] } };
  const xml = await zipText(await exportToXlsx([broken]), SHEET1);
  assert.doesNotMatch(xml, /autoFilter/);
});

test("odd filter columns are read as far as they mean something", async () => {
  const bytes = await exportToXlsx(sheets({ type: "top10", count: 2 }));
  const read = async (columns) => {
    const patched = await patchZip(bytes, {
      [TABLE1]: (xml) =>
        xml.replace(/<filterColumn.*<\/filterColumn>/s, columns),
    });
    return (await importXlsx(patched)).sheets[1].tables[0];
  };
  // as in the ts-xlsx fixture table-filter-column-out-of-range
  const outside = await read(
    '<filterColumn colId="0" showButton="0"/><filterColumn colId="99" hiddenButton="1"/>'
  );
  assert.deepEqual(
    outside.columns.map((col) => col.hiddenButton),
    [true, undefined]
  );
  assert.equal(outside.columns.length, 2);
  for (const attrs of [
    'iconSet="3Arrows" iconId="3"',
    'iconSet="NoIcons" iconId="0"',
  ])
    assert.equal(
      (
        await read(
          `<filterColumn colId="1"><iconFilter ${attrs}/></filterColumn>`
        )
      ).filters,
      undefined
    );
});

test("a colour filter is read with its colour", async () => {
  const bytes = await exportToXlsx(sheets({ type: "top10", count: 2 }));
  const dxfs =
    '<dxfs count="5"><dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFFC000"/><bgColor rgb="FF000000"/></patternFill></fill></dxf>' +
    '<dxf><font><color rgb="FFFF0000"/></font></dxf>' +
    // as Excel writes them: a colour of a font, no fill, the automatic colour
    '<dxf><fill><patternFill patternType="solid"><fgColor rgb="FF156082"/><bgColor rgb="FFFFFFFF"/></patternFill></fill></dxf>' +
    '<dxf><fill><patternFill patternType="none"><fgColor indexed="64"/><bgColor indexed="65"/></patternFill></fill></dxf>' +
    '<dxf><fill><patternFill patternType="solid"><fgColor auto="1"/><bgColor indexed="65"/></patternFill></fill></dxf></dxfs>';
  const read = async (element) => {
    const filter = (xml) => xml.replace(/<top10[^>]*>/, element);
    const patched = await patchZip(bytes, {
      [SHEET1]: filter,
      [TABLE1]: filter,
      "xl/styles.xml": (xml) =>
        xml.replace(/<dxfs\b[^>]*?(\/>|>.*?<\/dxfs>)/s, dxfs),
    });
    const { sheets: found } = await importXlsx(patched);
    const { condition } = found[1].tables[0].filters[1];
    assert.deepEqual(found[0].filter[1].caljs, condition);
    assert.deepEqual(found[0].filter[1].rowhidden, rowhidden);
    return condition;
  };
  assert.deepEqual(await read('<colorFilter dxfId="0"/>'), {
    type: "cellColor",
    colors: ["#ffc000"],
  });
  for (const [element, type, color] of [
    ['<colorFilter dxfId="1" cellColor="0"/>', "fontColor", "#ff0000"],
    ['<colorFilter dxfId="2" cellColor="0"/>', "fontColor", "#156082"],
    ['<colorFilter dxfId="3"/>', "cellColor", "#ffffff"],
    ['<colorFilter dxfId="4" cellColor="0"/>', "fontColor", "#000000"],
  ])
    assert.deepEqual(await read(element), { type, colors: [color] });
});
