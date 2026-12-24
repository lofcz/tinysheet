import assert from "node:assert/strict";
import test from "node:test";
import { exportToXlsx } from "../dist/index.js";
import { importXlsx, patchZip, zipText } from "./helpers.mjs";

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

const FILL = '<fgColor rgb="FFFF0000"/><bgColor rgb="FFFFFFFF"/>';
const dxf = (colors, pattern = "solid") =>
  `<dxf><fill><patternFill patternType="${pattern}">${colors}</patternFill></fill></dxf>`;

/** The same filter of a sheet and of a table. */
const book = (condition, cells = celldata, more = {}) => [
  {
    name: "S",
    celldata: cells,
    ...more,
    config: { rowhidden },
    filter_select: range,
    filter: { 0: { caljs: condition, rowhidden, cindex: 0, stc: 0 } },
  },
  {
    name: "T",
    celldata: cells,
    ...more,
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
];

const formatsOf = (styles) => styles.match(/<dxf>.*?<\/dxf>/gs) ?? [];

/** The criteria of a part, with the format in place of its index. */
async function criteria(bytes, path) {
  const formats = formatsOf(await zipText(bytes, "xl/styles.xml"));
  const [, inner] = /<filterColumn colId="0">(.*?)<\/filterColumn>/s.exec(
    await zipText(bytes, path)
  );
  return inner.replace(/ dxfId="(\d+)"/, (_all, id) => ` ${formats[id]}`);
}
async function written(bytes) {
  const [sheet, table] = await Promise.all(
    ["xl/worksheets/sheet1.xml", "xl/tables/table1.xml"].map((path) =>
      criteria(bytes, path)
    )
  );
  assert.equal(sheet, table);
  return sheet;
}
async function comesBack(bytes, expected) {
  const { sheets } = await importXlsx(bytes);
  assert.deepEqual(sheets[0].filter[0].caljs, expected);
  assert.deepEqual(sheets[0].filter[0].rowhidden, rowhidden);
  assert.deepEqual(sheets[1].tables[0].filters[0], {
    condition: expected,
    rowhidden,
  });
}

test("a filter by the colour of cells is written and comes back", async () => {
  const bytes = await exportToXlsx(book(condition));
  assert.equal(await written(bytes), `<colorFilter ${dxf(FILL)}/>`);
  // once for both filters
  const styles = await zipText(bytes, "xl/styles.xml");
  assert.match(styles, /<dxfs count="1">/);
  assert.equal(formatsOf(styles).length, 1);
  await comesBack(bytes, condition);
});

test("a filter by the colour of fonts is written and comes back", async () => {
  const fonts = celldata.map(({ v: { bg, ...v }, ...at }) => ({
    ...at,
    v: { ...v, ...(bg ? { fc: bg } : {}) },
  }));
  const byFont = { type: "fontColor", colors: ["#ff0000"] };
  const bytes = await exportToXlsx(book(byFont, fonts));
  // as Excel does, as a fill
  assert.equal(
    await written(bytes),
    `<colorFilter ${dxf(FILL)} cellColor="0"/>`
  );
  await comesBack(bytes, byFont);
});

test("no fill and the automatic font colour are told from white and black", async () => {
  // the formats Excel writes for xlFilterNoFill, xlFilterAutomaticFontColor
  const cases = [
    [
      "cellColor",
      "bg",
      "#ffffff",
      "FFFFFFFF",
      dxf('<fgColor indexed="64"/><bgColor indexed="65"/>', "none"),
      "",
    ],
    [
      "fontColor",
      "fc",
      "#000000",
      "FF000000",
      dxf('<fgColor auto="1"/><bgColor indexed="65"/>'),
      ' cellColor="0"',
    ],
  ];
  for (const [type, key, color, argb, usual, end] of cases) {
    const byDefault = { type, colors: [color] };
    const cells = (...own) => [
      cell(0, "Name"),
      ...["Ann", "Bob", "Eve"].map((name, i) => ({
        r: i + 1,
        c: 0,
        v: { v: name, m: name, ...(own[i] ? { [key]: own[i] } : {}) },
      })),
    ];
    const plain = await exportToXlsx(
      book(byDefault, cells(null, "#ff0000", null))
    );
    assert.equal(await written(plain), `<colorFilter ${usual}${end}/>`);
    await comesBack(plain, byDefault);

    const own = await exportToXlsx(
      book(byDefault, cells(color, "#ff0000", color))
    );
    const format = dxf(`<fgColor rgb="${argb}"/><bgColor rgb="FFFFFFFF"/>`);
    assert.equal(await written(own), `<colorFilter ${format}${end}/>`);
    await comesBack(own, byDefault);

    // Excel has no filter for both
    const both = await exportToXlsx(
      book(byDefault, cells(color, "#ff0000", null))
    );
    assert.match(await written(both), /^<filters>/);
  }
});

test("colours Excel has no filter for leave the values they left", async () => {
  for (const colors of [["#ff0000", "#00ff00"], [], ["red<"], [null], "x"]) {
    const bytes = await exportToXlsx(book({ type: "cellColor", colors }));
    assert.equal(
      await written(bytes),
      '<filters><filter val="Ann"/><filter val="Eve"/></filters>'
    );
  }
});

test("formats of conditional formats and of filters do not mix", async () => {
  const rule = {
    type: "default",
    cellrange: [{ row: [1, 3], column: [0, 0] }],
    format: { textColor: "#0000ff" },
    conditionName: "textContains",
    conditionRange: [],
    conditionValue: ["A"],
  };
  const more = { luckysheet_conditionformat_save: [rule] };
  const bytes = await exportToXlsx(book(condition, celldata, more));
  assert.equal(await written(bytes), `<colorFilter ${dxf(FILL)}/>`);
  await comesBack(bytes, condition);
  const { sheets } = await importXlsx(bytes);
  assert.equal(
    sheets[0].luckysheet_conditionformat_save[0].format.textColor.toLowerCase(),
    "#0000ff"
  );
});

test("filters keep their colours in a workbook that is edited", async () => {
  // a source whose formats are others than those of an export
  const other = "<dxf><font><b/></font></dxf>";
  const yellow = dxf('<fgColor rgb="FFFFFF00"/><bgColor rgb="FFFFFFFF"/>');
  const source = await patchZip(await exportToXlsx(book(condition)), {
    "xl/styles.xml": (xml) =>
      xml.replace(
        /<dxfs\b.*<\/dxfs>/s,
        `<dxfs count="3">${other}${other.replace("b/", "i/")}${yellow}</dxfs>`
      ),
    "xl/worksheets/sheet1.xml": (xml) => xml.replace(/dxfId="0"/, 'dxfId="2"'),
    "xl/tables/table1.xml": (xml) => xml.replace(/dxfId="0"/, 'dxfId="2"'),
  });
  const { sheets, preservation } = await importXlsx(source);
  const kept = await exportToXlsx(sheets, { preservation });
  assert.equal(await written(kept), `<colorFilter ${yellow}/>`);

  sheets[0].filter[0].caljs = condition;
  sheets[1].tables[0].filters[0].condition = condition;
  const edited = await exportToXlsx(sheets, { preservation });
  assert.equal(await written(edited), `<colorFilter ${dxf(FILL)}/>`);
  const formats = formatsOf(await zipText(edited, "xl/styles.xml"));
  assert.equal(formats[0], other);
  assert.equal(formats[2], yellow);
  await comesBack(edited, condition);
});
