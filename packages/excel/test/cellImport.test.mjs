// Cells, styles and sheet settings of hand-written SpreadsheetML parts, for
// what a workbook library cannot be made to write.
import test from "node:test";
import assert from "node:assert/strict";
import JSZip from "jszip";
import { exportToXlsx } from "../dist/index.js";
import { cellMap, importXlsx, zipText } from "./helpers.mjs";

const NS =
  'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const RELS_NS =
  'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"';
const REL =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml";

const styleSheet = ({
  numFmts = "",
  fonts = '<font><sz val="11"/><name val="Calibri"/></font>',
  fills = '<fill><patternFill patternType="none"/></fill>',
  borders = "<border/>",
  styleXfs = '<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>',
  xfs = "<xf/>",
  dxfs = "",
} = {}) =>
  `${numFmts}<fonts>${fonts}</fonts><fills>${fills}</fills><borders>${borders}</borders><cellStyleXfs>${styleXfs}</cellStyleXfs><cellXfs>${xfs}</cellXfs>${dxfs}`;

/** Import a workbook made of the given parts; `sheets` are [name, xml] pairs. */
async function importBook({
  sheet = "<sheetData/>",
  sheets = [["S", sheet]],
  rels = "",
  styles = {},
  strings = "",
  theme,
  workbookPr = "",
  names = "",
  parts = {},
  encode,
}) {
  const zip = new JSZip();
  zip.file(
    "[Content_Types].xml",
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="${TYPE}.sheet.main+xml"/>${sheets
      .map(
        (_, i) =>
          `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="${TYPE}.worksheet+xml"/>`
      )
      .join("")}</Types>`
  );
  zip.file(
    "_rels/.rels",
    `<Relationships ${RELS_NS}><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`
  );
  zip.file(
    "xl/workbook.xml",
    `<workbook ${NS}>${workbookPr}<sheets>${sheets
      .map(
        ([name], i) =>
          `<sheet name="${name}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`
      )
      .join("")}</sheets>${names}</workbook>`
  );
  zip.file(
    "xl/_rels/workbook.xml.rels",
    `<Relationships ${RELS_NS}>${sheets
      .map(
        (_, i) =>
          `<Relationship Id="rId${i + 1}" Type="${REL}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`
      )
      .join(
        ""
      )}<Relationship Id="a" Type="${REL}/styles" Target="styles.xml"/><Relationship Id="b" Type="${REL}/theme" Target="theme/theme1.xml"/><Relationship Id="c" Type="${REL}/sharedStrings" Target="sharedStrings.xml"/></Relationships>`
  );
  sheets.forEach(([, xml], i) =>
    zip.file(
      `xl/worksheets/sheet${i + 1}.xml`,
      `<worksheet ${NS}>${xml}</worksheet>`
    )
  );
  if (rels) {
    zip.file(
      "xl/worksheets/_rels/sheet1.xml.rels",
      `<Relationships ${RELS_NS}>${rels}</Relationships>`
    );
  }
  zip.file(
    "xl/styles.xml",
    `<styleSheet ${NS}>${typeof styles === "string" ? styles : styleSheet(styles)}</styleSheet>`
  );
  if (strings) zip.file("xl/sharedStrings.xml", `<sst ${NS}>${strings}</sst>`);
  if (theme) zip.file("xl/theme/theme1.xml", theme);
  Object.entries(parts).forEach(([path, xml]) => zip.file(path, xml));
  for (const path of encode ? Object.keys(zip.files) : []) {
    if (/\.(xml|rels)$/.test(path))
      zip.file(path, encode(await zip.file(path).async("string")));
  }
  return importXlsx(
    await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" })
  );
}

const importSheet = async (parts) => (await importBook(parts)).sheets[0];
const row = (cells) => `<sheetData><row r="1">${cells}</row></sheetData>`;

// what these parts took before is minutes, or all memory there is
const LIMIT_MS = 15000;
async function quickly(parts) {
  const start = performance.now();
  const result = await importBook(parts);
  const elapsed = performance.now() - start;
  assert.ok(elapsed < LIMIT_MS, `took ${Math.round(elapsed)} ms`);
  return result.sheets[0];
}

const LAST_CELL =
  '<sheetData><row r="1048576"><c r="XFD1048576"><f>1</f><v>1</v></c></row></sheetData>';

test("column settings end at the last column", async () => {
  const sheet = await quickly({
    sheet:
      '<cols><col min="16384" max="2000000000" width="10"/></cols><sheetData/>',
  });
  assert.deepEqual(Object.keys(sheet.config.columnlen), ["16383"]);
});

test("columns and rows of size 0 are hidden, xsd:boolean may be spelled out", async () => {
  const { config } = await importSheet({
    sheet:
      '<cols><col min="1" max="1" width="0" customWidth="1"/><col min="2" max="2" hidden="true" width="10"/><col min="3" max="3" width="10" customWidth="0"/></cols><sheetData><row r="1" ht="0" customHeight="1"/><row r="2" ht="15" customHeight="0"/></sheetData>',
  });
  assert.deepEqual(config.colhidden, { 0: 0, 1: 0 });
  assert.deepEqual(config.columnlen, { 1: 78, 2: 78 });
  assert.deepEqual(config.customWidth, { 0: 1 });
  assert.deepEqual(config.rowhidden, { 0: 0 });
  assert.deepEqual(config.rowlen, { 1: 20 });
  assert.deepEqual(config.customHeight, { 0: 1 });
});

test("a merge named from its far corner is read, one off the sheet is not", async () => {
  const sheet = await importSheet({
    sheet: `${row('<c r="A1"><v>1</v></c>')}<mergeCells><mergeCell ref="B2:A1"/><mergeCell ref="C0:D1"/><mergeCell ref=""/><mergeCell ref="A1:A99999999"/></mergeCells>`,
  });
  assert.deepEqual(sheet.config.merge, { "0_0": { r: 0, c: 0, rs: 2, cs: 2 } });
});

test("many large merges import without delay", async () => {
  const sheet = await quickly({
    sheet: `<sheetData/><mergeCells>${Array.from(
      { length: 10000 },
      (_, i) => `<mergeCell ref="A${i * 6 + 1}:XFD${i * 6 + 6}"/>`
    ).join("")}</mergeCells>`,
  });
  assert.equal(Object.keys(sheet.config.merge).length, 10000);
});

test("a validation and a link over a whole used sheet import without delay", async () => {
  const sheet = await quickly({
    sheet: `${LAST_CELL}<dataValidations><dataValidation type="whole" sqref="A1:XFD1048576"><formula1>1</formula1></dataValidation></dataValidations><hyperlinks><hyperlink ref="A1:XFD1048576" location="A1"/></hyperlinks>`,
  });
  assert.equal(sheet.dataVerification["999_25"].type, "number_integer");
  assert.equal(sheet.hyperlink["999_25"].linkAddress, "A1");
});

test("thousands of external links import without delay", async () => {
  const count = 10000;
  const sheet = await quickly({
    sheet: `<sheetData/><hyperlinks>${Array.from(
      { length: count },
      (_, i) => `<hyperlink ref="A${i + 1}" r:id="rId${i}"/>`
    ).join("")}</hyperlinks>`,
    rels: Array.from(
      { length: count },
      (_, i) =>
        `<Relationship Id="rId${i}" Type="${REL}/hyperlink" Target="https://example.com/${i}" TargetMode="External"/>`
    ).join(""),
  });
  assert.equal(
    sheet.hyperlink[`${count - 1}_0`].linkAddress,
    `https://example.com/${count - 1}`
  );
});

test("a tint on a system colour without its last value does not stop the import", async () => {
  const sheet = await importSheet({
    sheet: row('<c r="A1" s="1"><v>7</v></c>'),
    theme:
      '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="O"><a:dk1><a:sysClr val="windowText"/></a:dk1><a:lt1><a:sysClr val="window"/></a:lt1></a:clrScheme></a:themeElements></a:theme>',
    styles: {
      fonts: '<font/><font><color theme="1" tint="0.5"/></font>',
      xfs: '<xf/><xf fontId="1"/>',
    },
  });
  assert.equal(cellMap(sheet).get("0_0").v, 7);
});

test("conditional formatting rules of the 2010 extension are read", async () => {
  // Excel stores a rule there when it refers to another sheet.
  const sheet = await importSheet({
    sheet:
      '<sheetData/><conditionalFormatting sqref="A1:A9"><cfRule type="cellIs" priority="1" operator="lessThan"><formula>5</formula></cfRule></conditionalFormatting><extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="cellIs" priority="2" operator="greaterThan" id="{1}"><xm:f>Other!$A$1</xm:f><x14:dxf><font><b/><color rgb="FFFF0000"/></font></x14:dxf></x14:cfRule><xm:sqref>B1:B4 D1</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>',
  });
  const [other, own] = sheet.luckysheet_conditionformat_save;
  assert.equal(own.conditionName, "lessThan");
  assert.equal(other.conditionName, "greaterThan");
  assert.deepEqual(other.conditionValue, ["=Other!$A$1"]);
  assert.deepEqual(other.format, { bold: true, textColor: "#FF0000" });
  assert.deepEqual(
    other.cellrange.map((x) => [x.row, x.column]),
    [
      [
        [0, 3],
        [1, 1],
      ],
      [
        [0, 0],
        [3, 3],
      ],
    ]
  );
});

test("a text rule keeps the reference it looks for", async () => {
  const rule = (type, priority, formula) =>
    `<cfRule type="${type}" priority="${priority}"><formula>${formula}</formula></cfRule>`;
  const sheet = await importSheet({
    sheet: `<sheetData/><conditionalFormatting sqref="A1:A9">${rule(
      "containsText",
      3,
      "NOT(ISERROR(SEARCH($C$1,A1)))"
    )}${rule("beginsWith", 2, "LEFT(A1,LEN($C$1))=$C$1")}${rule(
      "endsWith",
      1,
      'RIGHT(A1,LEN("x"))="x"'
    )}</conditionalFormatting>`,
  });
  assert.deepEqual(
    sheet.luckysheet_conditionformat_save.map((x) => x.conditionValue),
    [["=$C$1"], ["=$C$1"], ["x"]]
  );
});

for (const [label, xml] of [
  ["blocks", "<conditionalFormatting>".repeat(60000)],
  [
    "extension blocks",
    `<conditionalFormatting/>${"<x14:conditionalFormattings>".repeat(60000)}`,
  ],
  [
    "comments",
    `<conditionalFormatting sqref="A1">${"<!--".repeat(200000)}</conditionalFormatting>`,
  ],
]) {
  test(`unclosed conditional formatting ${label} import without delay`, () =>
    quickly({ sheet: `<sheetData/>${xml}` }));
}

test("unclosed differential styles import without delay", () =>
  quickly({
    sheet: "<sheetData/><conditionalFormatting/>",
    styles: "<dxfs>".repeat(200000),
  }));

const styled = (xfs, styles) =>
  importSheet({
    sheet: row(
      xfs
        .map(
          (_, i) =>
            `<c r="${String.fromCharCode(65 + i)}1" s="${i + 1}"><v>44000</v></c>`
        )
        .join("")
    ),
    styles: { ...styles, xfs: `<xf/>${xfs.join("")}` },
  }).then((sheet) => xfs.map((_, i) => cellMap(sheet).get(`0_${i}`)));

test("a cell looks as its own format record says, whatever apply* says", async () => {
  // [MS-OI29500], Part 1 Section 18.8.45: in cellXfs the attributes tell
  // whether a change of the named style reaches the cell.
  const styles = {
    fonts: '<font/><font><b/></font><font><i val="true"/></font>',
    fills:
      '<fill/><fill><patternFill patternType="solid"><fgColor rgb="FF00FF00"/></patternFill></fill>',
    borders: '<border/><border><left style="thin"/></border>',
    styleXfs:
      '<xf/><xf fontId="1" applyAlignment="1"><alignment horizontal="center"/></xf>',
  };
  const [own, plain, inherited] = await styled(
    [
      '<xf xfId="0" numFmtId="14" fontId="2" fillId="1" borderId="1" applyNumberFormat="0" applyFont="0" applyFill="0" applyBorder="0" applyAlignment="0"><alignment horizontal="right"/></xf>',
      '<xf xfId="1" fontId="0" applyAlignment="1"/>',
      '<xf xfId="1"/>',
    ],
    styles
  );
  assert.equal(own.m, "6/18/2020");
  assert.equal(own.it, 1);
  assert.equal(own.bg, "#00FF00");
  assert.equal(own.ht, 2);
  assert.equal(plain.ht, undefined);
  assert.equal(plain.bl, undefined);
  assert.equal(inherited.bl, 1);
});

test("defaults and spellings of style attributes", async () => {
  const [general, wrap, noPattern, unnamed, font, quoted] = await styled(
    [
      '<xf><alignment horizontal="general"/></xf>',
      '<xf><alignment wrapText="true"/></xf>',
      '<xf fillId="1"/>',
      '<xf fillId="2"/>',
      '<xf fontId="1"/>',
      '<xf quotePrefix="true"/>',
    ],
    {
      fonts:
        '<font/><font><b val="false"/><i val="true"/><u val="none"/><name val="A&amp;B"/></font>',
      fills:
        '<fill/><fill><patternFill patternType="none"><fgColor rgb="FFFF0000"/></patternFill></fill><fill><patternFill><fgColor rgb="FFFF0000"/></patternFill></fill>',
    }
  );
  assert.equal(general.ht, undefined, "numbers stay on the right");
  assert.equal(wrap.tb, "2");
  assert.equal(noPattern.bg, undefined);
  assert.equal(unnamed.bg, undefined);
  assert.deepEqual([font.bl, font.it, font.un], [0, 1, 0]);
  assert.equal(font.ff, "A&B");
  assert.equal(quoted.qp, 1);
});

test("a cell without a style index has the first format record", async () => {
  const sheet = await importSheet({
    sheet: row('<c r="A1"><v>1</v></c>'),
    styles: {
      fonts: '<font><b/><sz val="20"/><name val="Arial"/></font>',
      xfs: '<xf fontId="0"/>',
    },
  });
  const cell = cellMap(sheet).get("0_0");
  assert.deepEqual([cell.bl, cell.fs, cell.ff], [1, 20, "Arial"]);
});

test("number formats of differential styles do not replace those of cells", async () => {
  const [custom, builtIn] = await styled(
    ['<xf numFmtId="164"/>', '<xf numFmtId="2"/>'],
    {
      numFmts:
        '<numFmts count="1"><numFmt numFmtId="164" formatCode="0.0"/></numFmts>',
      dxfs: '<dxfs count="2"><dxf><numFmt numFmtId="164" formatCode="yyyy"/></dxf><dxf><numFmt numFmtId="2" formatCode="yyyy"/></dxf></dxfs>',
    }
  );
  assert.equal(custom.m, "44000.0");
  assert.equal(builtIn.m, "44000.00");
});

test("protection is read from any spelling of the attributes", async () => {
  const result = await importBook({
    workbookPr: "<workbookProtection lockStructure='true'/>",
    sheet:
      "<sheetViews><sheetView showGridLines = 'false' rightToLeft='1' workbookViewId='0'/></sheetViews><sheetData/><sheetProtection sheet='1' formatCells='0'/><protectedRanges><protectedRange name='A > B' sqref='A1:B2'/></protectedRanges>",
  });
  const [sheet] = result.sheets;
  assert.equal(sheet.showGridLines, 0);
  assert.equal(sheet.rightToLeft, true);
  assert.equal(sheet.config.authority.sheet, 1);
  assert.equal(sheet.config.authority.formatCells, 1);
  assert.deepEqual(sheet.config.authority.allowRangeList, [
    { name: "A > B", sqref: "$A$1:$B$2" },
  ]);
  assert.equal(sheet.workbookProtection.lockStructure, true);
});

for (const tag of [
  "<sheetProtection ",
  "<sheetView ",
  "<protectedRanges>",
  "<protectedRange ",
]) {
  test(`unclosed ${tag} tags import without delay`, () =>
    quickly({ sheet: `<sheetData/>${tag.repeat(100000)}` }));
}

const strings = async (...items) => {
  const sheet = await importSheet({
    sheet: row(
      items
        .map(
          (_, i) =>
            `<c r="${String.fromCharCode(65 + i)}1" t="s" s="1"><v>${i}</v></c>`
        )
        .join("")
    ),
    strings: items.map((x) => `<si>${x}</si>`).join(""),
    styles: {
      fonts:
        '<font/><font><b/><i/><u/><strike/><color rgb="FFFF0000"/><sz val="12"/><name val="Arial"/></font>',
      xfs: '<xf/><xf fontId="1"/>',
    },
  });
  return items.map((_, i) => cellMap(sheet).get(`0_${i}`));
};

test("escaped characters are decoded once", async () => {
  const cells = await strings(
    "<t>_x005F_x000D_</t>",
    "<t>a&amp;#10;b</t>",
    "<t>_x0041__x000D_B</t>",
    "<t><![CDATA[a<b&amp;]]>&amp;c</t>"
  );
  assert.deepEqual(
    cells.map((cell) => cell.v),
    ["_x000D_", "a&#10;b", "AB", "a<b&amp;&c"]
  );
});

test("a run with properties does not take the font of its cell", async () => {
  const [mixed, off] = await strings(
    '<r><t>a</t></r><r><rPr><sz val="11"/><rFont val="Calibri"/></rPr><t>b</t></r>',
    '<r><rPr><b val="0"/><i val="false"/><u val="none"/><strike val="0"/><vertAlign val="baseline"/></rPr><t>c</t></r>'
  );
  assert.deepEqual(mixed.ct.s, [
    { v: "a", ff: "Arial", fc: "#FF0000", fs: 12, cl: 1, un: 1, bl: 1, it: 1 },
    { v: "b", ff: "Calibri", fs: 11 },
  ]);
  assert.deepEqual(off.ct.s, [
    { v: "c", ff: "Arial", fs: 12, cl: 0, un: 0, bl: 0, it: 0 },
  ]);
});

test("unclosed phonetic runs import without delay", () =>
  quickly({
    sheet: row('<c r="A1" t="s"><v>0</v></c>'),
    strings: `<si><t>a</t>${"<rPh>".repeat(200000)}</si>`,
  }));

const dates = async (workbookPr, ...cells) => {
  const formats = [...new Set(cells.map(([id]) => id))];
  const sheet = await importSheet({
    workbookPr,
    sheet: row(
      cells
        .map(
          ([id, type, v], i) =>
            `<c r="${String.fromCharCode(65 + i)}1" t="${type}" s="${formats.indexOf(id)}"><v>${v}</v></c>`
        )
        .join("")
    ),
    styles: { xfs: formats.map((id) => `<xf numFmtId="${id}"/>`).join("") },
  });
  return cells.map((_, i) => cellMap(sheet).get(`0_${i}`));
};

test("ISO 8601 cells do not depend on the time zone", async () => {
  const zone = process.env.TZ;
  process.env.TZ = "America/New_York";
  try {
    const values = (
      await dates(
        "",
        [22, "d", "2020-07-01T12:00:00"],
        [22, "d", "2020-07-01T12:00:00Z"],
        [22, "d", "2020-07-01T12:00:00+06:00"],
        [14, "d", "2020-07-01"],
        [14, "d", "1900-01-15"],
        [14, "d", "1900-03-01"],
        [20, "d", "18:00:00"]
      )
    ).map((cell) => cell.v);
    assert.deepEqual(values, [44013.5, 44013.5, 44013.25, 44013, 15, 61, 0.75]);
  } finally {
    if (zone === undefined) delete process.env.TZ;
    else process.env.TZ = zone;
  }
});

test("only calendar dates move between the date systems", async () => {
  const cells = await dates(
    '<workbookPr date1904="1"/>',
    [14, "n", 42551],
    [14, "d", "2020-07-01"],
    [46, "n", 1.5],
    [18, "n", 0.5]
  );
  assert.deepEqual(
    cells.map((cell) => [cell.v, cell.m]),
    [
      [44013, "7/1/2020"],
      [44013, "7/1/2020"],
      [1.5, "36:00:00"],
      [0.5, "12:00 PM"],
    ]
  );
});

test("validation formulas are read from their elements", async () => {
  const { dataVerification: dv } = await importSheet({
    sheet: `<sheetData/><dataValidations>
<dataValidation type="time" operator="greaterThan" sqref="A1"><formula1>0.75</formula1></dataValidation>
<dataValidation type="whole" operator="lessThan" sqref="A2"><formula1 xml:space="preserve">5</formula1></dataValidation>
<dataValidation type="list" sqref="A3"><formula1>"formula1,&lt;formula2&gt;,formula3"</formula1></dataValidation>
<dataValidation type="date" sqref="A4"><formula1>44013</formula1><formula2>TODAY()</formula2></dataValidation>
</dataValidations><extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataValidations xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidation type="whole" operator="between"><x14:formula1><xm:f>Other!$A$1</xm:f></x14:formula1><x14:formula2><xm:f>9</xm:f></x14:formula2><xm:sqref>B1</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>`,
  });
  const rule = (key) => [
    dv[key].type,
    dv[key].type2,
    dv[key].value1,
    dv[key].value2,
  ];
  assert.deepEqual(rule("0_0"), ["time", "laterThan", "18:00:00", ""]);
  assert.deepEqual(rule("1_0"), ["number_integer", "lessThan", "5", ""]);
  assert.equal(dv["2_0"].value1, "formula1,<formula2>,formula3");
  assert.equal(dv["2_0"].value2, "");
  assert.deepEqual(rule("3_0"), ["date", "between", "2020-07-01", "=TODAY()"]);
  assert.deepEqual(rule("0_1"), [
    "number_integer",
    "between",
    "=Other!$A$1",
    "9",
  ]);
});

test("the location of an external link is a place in its target", async () => {
  const { hyperlink } = await importSheet({
    sheet:
      '<sheetData/><hyperlinks><hyperlink ref="A1" r:id="rId1" location="part"/><hyperlink ref="A2" location="S!B2"/><hyperlink ref="A3" r:id="rId1"/></hyperlinks>',
    rels: `<Relationship Id="rId1" Type="${REL}/hyperlink" Target="https://example.com/a?x=1&amp;y=2" TargetMode="External"/>`,
  });
  const link = (key) => [hyperlink[key].linkType, hyperlink[key].linkAddress];
  assert.deepEqual(link("0_0"), [
    "webpage",
    "https://example.com/a?x=1&y=2#part",
  ]);
  assert.deepEqual(link("1_0"), ["cellrange", "S!B2"]);
  assert.deepEqual(link("2_0"), ["webpage", "https://example.com/a?x=1&y=2"]);
});

test("the selection is the one of the active pane", async () => {
  const sheet = await importSheet({
    sheet:
      '<sheetViews><sheetView tabSelected="true" zoomScale="0" workbookViewId="0"><pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/><selection pane="topRight" activeCell="B1"/><selection pane="bottomLeft" activeCell="A2"/><selection pane="bottomRight" activeCell="D9" sqref="D9"/></sheetView></sheetViews><sheetData/>',
  });
  assert.deepEqual(sheet.luckysheet_select_save[0].row, [8, 8]);
  assert.deepEqual(sheet.luckysheet_select_save[0].column, [3, 3]);
  assert.equal(sheet.status, "1");
  assert.equal(sheet.zoomRatio, 1);
  const bad = await importSheet({
    sheet:
      '<sheetViews><sheetView workbookViewId="0"><selection activeCell=""/></sheetView></sheetViews><sheetData/>',
  });
  // no cell: the first one, which is the default
  assert.deepEqual(bad.luckysheet_select_save?.[0].row ?? [0, 0], [0, 0]);
});

test("a local name belongs to its sheet when the sheet name is escaped", async () => {
  const { sheets } = await importBook({
    sheets: [
      ["First", "<sheetData/>"],
      ["R&amp;D", "<sheetData/>"],
    ],
    names:
      '<definedNames><definedName name="rate" localSheetId="1">1</definedName></definedNames>',
  });
  assert.equal(sheets[0].definedNames, undefined);
  assert.equal(sheets[1].name, "R&D");
  assert.equal(sheets[1].definedNames[0].name, "rate");
});

test("deeply nested @ operators import without delay", async () => {
  const depth = 20000;
  const sheet = await quickly({
    sheet: row(
      `<c r="A1"><f>${"_xlfn.SINGLE(".repeat(depth)}A1:A2${")".repeat(depth)}</f><v>1</v></c>`
    ),
  });
  const { f } = cellMap(sheet).get("0_0");
  assert.equal(f, `=${"@".repeat(depth)}A1:A2`);
});

test("a picture anchored beyond the last cell ends there", async () => {
  const at = (name, index) =>
    `<xdr:${name}><xdr:col>${index}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${index}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${name}>`;
  const sheet = await quickly({
    sheet: `<cols><col min="2" max="2" width="20"/></cols><sheetData/><drawing r:id="rId1"/>`,
    rels: `<Relationship Id="rId1" Type="${REL}/drawing" Target="../drawings/drawing1.xml"/>`,
    parts: {
      "xl/drawings/drawing1.xml": `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL}"><xdr:twoCellAnchor>${at("from", 0)}${at("to", 2000000000)}<xdr:pic><xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill></xdr:pic></xdr:twoCellAnchor></xdr:wsDr>`,
      "xl/drawings/_rels/drawing1.xml.rels": `<Relationships ${RELS_NS}><Relationship Id="rId1" Type="${REL}/image" Target="../media/image1.png"/></Relationships>`,
      "xl/media/image1.png": new Uint8Array([1, 2, 3]),
    },
  });
  assert.equal(sheet.images.length, 1);
  assert.ok(Number.isFinite(sheet.images[0].width));
});

test("a sheet part outside xl/worksheets has its pictures", async () => {
  const at = (name, index) =>
    `<xdr:${name}><xdr:col>${index}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${index}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${name}>`;
  const { sheets } = await importBook({
    parts: {
      "xl/_rels/workbook.xml.rels": `<Relationships ${RELS_NS}><Relationship Id="rId1" Type="${REL}/worksheet" Target="tabs/s.xml"/></Relationships>`,
      "xl/tabs/s.xml": `<worksheet ${NS}><sheetData/><drawing r:id="rId1"/></worksheet>`,
      "xl/tabs/_rels/s.xml.rels": `<Relationships ${RELS_NS}><Relationship Id="rId1" Type="${REL}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`,
      "xl/drawings/drawing1.xml": `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL}"><xdr:twoCellAnchor>${at("from", 0)}${at("to", 2)}<xdr:pic><xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill></xdr:pic></xdr:twoCellAnchor></xdr:wsDr>`,
      "xl/drawings/_rels/drawing1.xml.rels": `<Relationships ${RELS_NS}><Relationship Id="rId1" Type="${REL}/image" Target="../media/image1.png"/></Relationships>`,
      "xl/media/image1.png": new Uint8Array([1, 2, 3]),
    },
  });
  assert.equal(sheets[0].images.length, 1);
});

test("a column of calculated checkboxes imports without delay", async () => {
  const bytes = await exportToXlsx([
    {
      name: "S",
      order: 0,
      celldata: Array.from({ length: 100000 }, (_, r) => ({
        r,
        c: 0,
        v: {
          f: "=1=1",
          v: true,
          m: "TRUE",
          ct: { fa: "General", t: "b" },
          cb: 1,
        },
      })),
    },
  ]);
  const start = performance.now();
  const result = await importXlsx(bytes);
  const elapsed = performance.now() - start;
  assert.ok(elapsed < LIMIT_MS, `took ${Math.round(elapsed)} ms`);
  assert.equal(result.sheets[0].data[99999][0].cb, 1);
});

test("unclosed records of pictures in cells import without delay", () =>
  quickly({
    sheet: row('<c r="A1" vm="1"><v>1</v></c>'),
    parts: {
      "xl/metadata.xml": `<metadata ${NS}><metadataTypes><metadataType name="XLRICHVALUE"/></metadataTypes>${"<futureMetadata>".repeat(60000)}</metadata>`,
    },
  }));

test("a system colour without its last value is black, the window white", async () => {
  const sheet = await importSheet({
    sheet: row('<c r="A1" s="1"><v>1</v></c><c r="B1" s="2"><v>2</v></c>'),
    theme:
      '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="O"><a:dk1><a:sysClr val="windowText"/></a:dk1><a:lt1><a:sysClr val="window"/></a:lt1></a:clrScheme></a:themeElements></a:theme>',
    styles: {
      fonts:
        '<font/><font><color theme="1"/></font><font><color theme="0"/></font>',
      xfs: '<xf/><xf fontId="1"/><xf fontId="2"/>',
    },
  });
  const cells = cellMap(sheet);
  assert.equal(cells.get("0_0").fc, "#000000");
  assert.equal(cells.get("0_1").fc, "#FFFFFF");
});

test("a long shared formula imports without delay and is right in every cell", async () => {
  const count = 50000;
  const terms = 2000;
  const sheet = await quickly({
    sheet: `<sheetData>${Array.from(
      { length: count },
      (_, i) =>
        `<row r="${i + 1}"><c r="A${i + 1}"><f t="shared" si="0" ${
          i ? "/>" : `ref="A1:A${count}">${"B1+".repeat(terms)}$C$1</f>`
        }<v>1</v></c></row>`
    ).join("")}</sheetData>`,
  });
  for (const r of [0, 1, count - 1]) {
    assert.equal(
      sheet.data[r][0].f,
      `=${`B${r + 1}+`.repeat(terms)}$C$1`,
      `row ${r + 1}`
    );
    assert.equal(sheet.data[r][0].sharedFormula, undefined);
  }
  assert.equal(sheet.sharedFormulas, undefined);
});

test("a shared formula of a table column names its columns alone", async () => {
  const sheet = await importSheet({
    sheet:
      '<sheetData><row r="1"><c r="A1" t="str"><v>x</v></c><c r="B1" t="str"><v>y</v></c></row><row r="2"><c r="A2"><v>1</v></c><c r="B2"><f t="shared" si="0" ref="B2:B4">T[[#This Row],[x]]*A2</f><v>1</v></c></row><row r="3"><c r="A3"><v>2</v></c><c r="B3"><f t="shared" si="0"/><v>4</v></c></row><row r="4"><c r="B4"><f t="shared" si="0"/><v>0</v></c></row></sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts>',
    rels: `<Relationship Id="rId1" Type="${REL}/table" Target="../tables/table1.xml"/>`,
    parts: {
      "xl/tables/table1.xml": `<table ${NS} id="1" name="T" displayName="T" ref="A1:B3"><tableColumns count="2"><tableColumn id="1" name="x"/><tableColumn id="2" name="y"/></tableColumns></table>`,
    },
  });
  assert.equal(sheet.data[1][1].f, "=[@x]*A2");
  assert.equal(sheet.data[2][1].f, "=[@x]*A3");
  assert.equal(sheet.data[3][1].f, "=T[[#This Row],[x]]*A4");
});

test("formulas of rules show the bare function names", async () => {
  const sheet = await importSheet({
    sheet:
      '<sheetData/><conditionalFormatting sqref="A1:A9"><cfRule type="expression" priority="2"><formula>_xlfn.ISFORMULA(A1)</formula></cfRule><cfRule type="cellIs" priority="1" operator="equal"><formula>_xlfn.XLOOKUP(1,B:B,C:C)</formula></cfRule></conditionalFormatting><dataValidations><dataValidation type="custom" sqref="A1"><formula1>_xlfn.ISFORMULA(A1)</formula1></dataValidation><dataValidation type="list" sqref="A2"><formula1>_xlfn.ANCHORARRAY(D1)</formula1></dataValidation><dataValidation type="list" sqref="A3"><formula1>"_xlfn.a,b"</formula1></dataValidation></dataValidations>',
  });
  assert.deepEqual(
    sheet.luckysheet_conditionformat_save.map((x) => x.conditionValue),
    [["=ISFORMULA(A1)"], ["=XLOOKUP(1,B:B,C:C)"]]
  );
  const { dataVerification: dv } = sheet;
  assert.equal(dv["0_0"].value1, "ISFORMULA(A1)");
  assert.equal(dv["1_0"].value1, "=D1#");
  assert.equal(dv["2_0"].value1, "_xlfn.a,b");
});

test("a time rule survives export and import", async () => {
  const sheet = await importSheet({
    sheet:
      '<sheetData/><dataValidations><dataValidation type="time" operator="between" sqref="A1"><formula1>0.375</formula1><formula2>0.75</formula2></dataValidation></dataValidations>',
  });
  const again = (await importXlsx(await exportToXlsx([sheet]))).sheets[0];
  for (const { dataVerification: dv } of [sheet, again]) {
    const { type, type2, value1, value2 } = dv["0_0"];
    assert.deepEqual(
      [type, type2, value1, value2],
      ["time", "between", "09:00:00", "18:00:00"]
    );
  }
});

test("default and own sizes come back as they were", async () => {
  // widths as Excel stores them: whole pixels of 1/7 character, in 1/256
  const stored = (px) => Math.floor((px / 7) * 256) / 256;
  const widths = Array.from({ length: 300 }, (_, i) => stored(i * 5 + 2));
  const cols = widths
    .map(
      (w, i) =>
        `<col min="${i + 3}" max="${i + 3}" width="${w}" customWidth="1"/>`
    )
    .join("");
  const sheet = await importSheet({
    sheet: `<sheetFormatPr defaultColWidth="${stored(90)}" defaultRowHeight="30" customHeight="1"/><cols>${cols}</cols><sheetData><row r="2" ht="45" customHeight="1"><c r="A2"><v>1</v></c></row></sheetData>`,
  });
  assert.equal(sheet.defaultRowHeight, 40);
  assert.deepEqual(sheet.config.rowlen, { 1: 60 });
  assert.equal(Object.keys(sheet.config.columnlen).length, widths.length);
  const bytes = await exportToXlsx([sheet]);
  const xml = await zipText(bytes, "xl/worksheets/sheet1.xml");
  const format = /<sheetFormatPr\b[^>]*>/.exec(xml)[0];
  assert.match(format, new RegExp(`defaultColWidth="${stored(90)}"`));
  assert.match(format, /defaultRowHeight="30"/);
  assert.deepEqual(
    [...xml.matchAll(/<col\b[^>]*\bwidth="([^"]*)"/g)].map((m) => Number(m[1])),
    widths
  );
  const again = (await importXlsx(bytes)).sheets[0];
  assert.equal(again.defaultColWidth, sheet.defaultColWidth);
  assert.equal(again.defaultRowHeight, sheet.defaultRowHeight);
  assert.deepEqual(again.config.columnlen, sheet.config.columnlen);
  assert.deepEqual(again.config.rowlen, sheet.config.rowlen);
});

test("a base column width leads to Excel's default width", async () => {
  // 10 digits of 7px and 5px, rounded up to a multiple of 8: 80px
  const sheet = await importSheet({
    sheet:
      '<sheetFormatPr baseColWidth="10" defaultRowHeight="15"/><sheetData/>',
  });
  assert.equal(sheet.defaultColWidth, Math.round((80 / 7 - 0.83) * 8 + 5));
});

for (const encoding of ["utf-16le", "utf-16be"]) {
  test(`parts in ${encoding} import and are preserved`, async () => {
    const encode = (text) => {
      const bytes = Buffer.from(
        `\uFEFF<?xml version="1.0" encoding="UTF-16"?>${text}`,
        "utf16le"
      );
      return encoding === "utf-16be" ? bytes.swap16() : bytes;
    };
    const result = await importBook({
      sheets: [["Přehled", row('<c r="A1" t="s"><v>0</v></c>')]],
      strings: "<si><t>žluťoučký 漢字 😀</t></si>",
      encode,
    });
    assert.equal(result.sheets[0].name, "Přehled");
    assert.equal(cellMap(result.sheets[0]).get("0_0").v, "žluťoučký 漢字 😀");
    const bytes = await exportToXlsx(result.sheets, {
      preservation: result.preservation,
    });
    const again = (await importXlsx(bytes)).sheets[0];
    assert.equal(cellMap(again).get("0_0").v, "žluťoučký 漢字 😀");
  });
}

const tableBook = (ref, count, filterColumns, sheetData) => ({
  sheet: `${sheetData}<tableParts count="1"><tablePart r:id="rId1"/></tableParts>`,
  rels: `<Relationship Id="rId1" Type="${REL}/table" Target="../tables/table1.xml"/>`,
  parts: {
    "xl/tables/table1.xml": `<table ${NS} id="1" name="T" displayName="T" ref="${ref}"><autoFilter ref="${ref}">${filterColumns}</autoFilter><tableColumns count="${count}">${Array.from(
      { length: count },
      (_, i) => `<tableColumn id="${i + 1}" name="c${i}"/>`
    ).join("")}</tableColumns></table>`,
  },
});

test("value filters hide the rows of the texts not listed", async () => {
  const cell = (ref, text) =>
    text == null ? "" : `<c r="${ref}" t="str"><v>${text}</v></c>`;
  const rows = [
    ["h1", "h2"],
    ["a", "x"],
    ["b", null],
    [null, "x"],
    ["a", "y"],
    [null, null],
  ];
  const { tables } = await importSheet(
    tableBook(
      "A1:B6",
      2,
      '<filterColumn colId="0"><filters blank="1"><filter val="a"/></filters></filterColumn><filterColumn colId="1"><filters><filter val="x"/></filters></filterColumn>',
      `<sheetData>${rows
        .map(
          ([a, b], i) =>
            `<row r="${i + 1}"${[2, 4, 5].includes(i) ? ' hidden="1"' : ""}>${cell(`A${i + 1}`, a)}${cell(`B${i + 1}`, b)}</row>`
        )
        .join("")}</sheetData>`
    )
  );
  assert.deepEqual(tables[0].filters, {
    0: { condition: { type: "values", hidden: ["b"] }, rowhidden: { 2: 0 } },
    1: {
      condition: { type: "values", hidden: ["y", ""] },
      rowhidden: { 2: 0, 4: 0, 5: 0 },
    },
  });
});

test("filters over thousands of columns of the full height import without delay", async () => {
  const count = 16384;
  const { tables } = await quickly(
    tableBook(
      "A1:XFD1048576",
      count,
      Array.from(
        { length: count },
        (_, i) =>
          `<filterColumn colId="${i}"><filters><filter val="a"/></filters></filterColumn>`
      ).join(""),
      '<sheetData><row r="2"><c r="A2" t="str"><v>a</v></c></row><row r="3" hidden="1"><c r="B3" t="str"><v>b</v></c></row></sheetData>'
    )
  );
  assert.equal(Object.keys(tables[0].filters).length, count);
  assert.deepEqual(tables[0].filters[0].rowhidden, { 2: 0 });
});

test("packages Excel puts right import", async () => {
  const broken = async (change) => {
    const zip = await JSZip.loadAsync(
      await exportToXlsx([
        {
          name: "S",
          celldata: [
            { r: 0, c: 0, v: { v: 1, m: "1", ct: { fa: "General", t: "n" } } },
          ],
        },
      ])
    );
    const out = new JSZip();
    for (const entry of Object.values(zip.files)) {
      if (entry.dir) continue;
      const [name, content] = change(
        entry.name,
        await entry.async("uint8array")
      );
      out.file(name, content);
    }
    const bytes = await out.generateAsync({ type: "nodebuffer" });
    return (await importXlsx(bytes)).sheets[0];
  };
  // System.IO.Compression wrote Windows separators
  const windows = await broken((name, content) => [
    name.replace(/\//g, "\\"),
    content,
  ]);
  assert.equal(cellMap(windows).get("0_0").v, 1);

  const cell = (ref, v) => `<c r="${ref}"><v>${v}</v></c>`;
  const rows = await broken((name, content) => [
    name,
    /sheet1\.xml$/.test(name)
      ? `<worksheet ${NS}><sheetData><row r="0">${cell("A0", 9)}</row><row r="3" ht="30">${cell("B3", 2)}${cell("XFE3", 9)}</row><row r="1">${cell("A1", 1)}</row><row r="3">${cell("A3", 3)}</row><row r="16777217">${cell("A16777217", 9)}</row></sheetData></worksheet>`
      : content,
  ]);
  assert.deepEqual(
    [...cellMap(rows)].map(([key, v]) => [key, v.v]),
    [
      ["0_0", 1],
      ["2_0", 3],
      ["2_1", 2],
    ]
  );
  assert.equal(rows.config.rowlen[2], 40);

  const latin = await broken((name, content) => [
    name,
    /sheet1\.xml$/.test(name)
      ? Buffer.from(
          `<?xml version="1.0" encoding="ISO-8859-1"?><worksheet ${NS}>${row('<c r="A1" t="inlineStr"><is><t>Série</t></is></c>')}</worksheet>`,
          "latin1"
        )
      : content,
  ]);
  assert.equal(cellMap(latin).get("0_0").v, "Série");
});

const lookOf = (sheet) => {
  const cells = cellMap(sheet);
  return {
    cells,
    borders: new Map(
      (sheet.config.borderInfo ?? []).map((b) => [
        `${b.value.row_index}_${b.value.col_index}`,
        b.value,
      ])
    ),
  };
};

test("patterns and gradients become the mix of their colours", async () => {
  const pattern = (type, colors = "") =>
    `<fill><patternFill patternType="${type}">${colors}</patternFill></fill>`;
  const { cells } = lookOf(
    await importSheet({
      sheet: row(
        [1, 2, 3, 4, 5]
          .map((s, i) => `<c r="${"ABCDE"[i]}1" s="${s}"/>`)
          .join("")
      ),
      styles: {
        fills: `<fill><patternFill patternType="none"/></fill>${pattern("gray125")}${pattern("mediumGray", '<fgColor rgb="FFFF0000"/><bgColor rgb="FF0000FF"/>')}${pattern("solid", '<fgColor indexed="64"/><bgColor rgb="FF00FF00"/>')}${pattern("solid", '<fgColor theme="4"/>')}<fill><gradientFill degree="90"><stop position="1"><color rgb="FF000000"/></stop><stop position="0"><color rgb="FFFFFFFF"/></stop></gradientFill></fill>`,
        xfs: [0, 1, 2, 3, 4, 5]
          .map(
            (f) => `<xf numFmtId="0" fontId="0" fillId="${f}" borderId="0"/>`
          )
          .join(""),
      },
    })
  );
  // the last-but-one is accent 1 of Office's theme: the file has none
  assert.deepEqual(
    [0, 1, 2, 3, 4].map((c) => cells.get(`0_${c}`).bg),
    ["#DFDFDF", "#800080", "#000000", "#4472C4", "#808080"]
  );
});

test("diagonal borders come back", async () => {
  const edge =
    '<left/><right/><top/><bottom/><diagonal style="thin"><color rgb="FFFF0000"/></diagonal>';
  const sheet = await importSheet({
    sheet: row('<c r="A1" s="1"/><c r="B1" s="2"/><c r="C1" s="3"/>'),
    styles: {
      borders: `<border/><border diagonalDown="1">${edge}</border><border diagonalUp="1" diagonalDown="1">${edge}</border><border>${edge}</border>`,
      xfs: [0, 1, 2, 3]
        .map((b) => `<xf numFmtId="0" fontId="0" fillId="0" borderId="${b}"/>`)
        .join(""),
    },
  });
  const check = (read) => {
    const { borders } = lookOf(read);
    const line = { style: 1, color: "#FF0000" };
    assert.deepEqual({ ...borders.get("0_0")?.s }, line);
    assert.equal(borders.get("0_0").u, undefined);
    assert.deepEqual({ ...borders.get("0_1").s }, line);
    assert.deepEqual({ ...borders.get("0_1").u }, line);
    assert.equal(borders.get("0_2"), undefined);
  };
  check(sheet);
  check((await importXlsx(await exportToXlsx([sheet]))).sheets[0]);
});

test("the outer cells of a merged area keep its borders", async () => {
  const sheet = await importSheet({
    sheet: `${row('<c r="A1"><v>1</v></c><c r="B1" s="1"/>')}<mergeCells><mergeCell ref="A1:B1"/></mergeCells>`,
    styles: {
      borders:
        '<border/><border><left/><right style="thick"><color rgb="FF00FF00"/></right><top/><bottom/><diagonal/></border>',
      xfs: '<xf/><xf numFmtId="0" fontId="0" fillId="0" borderId="1"/>',
    },
  });
  assert.deepEqual(
    { ...lookOf(sheet).borders.get("0_1")?.r },
    { style: 13, color: "#00FF00" }
  );
});

test("blank cells have the format of their row or column", async () => {
  const { cells } = lookOf(
    await importSheet({
      sheet:
        '<cols><col min="2" max="16384" width="9" style="1"/></cols><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="C1" s="0"/></row><row r="2" s="2" customFormat="1"><c r="C2"><v>1</v></c></row><row r="3" s="2"/></sheetData>',
      styles: {
        fills: ["none", "FF111111", "FF222222"]
          .map(
            (c) =>
              `<fill>${c === "none" ? '<patternFill patternType="none"/>' : `<patternFill patternType="solid"><fgColor rgb="${c}"/></patternFill>`}</fill>`
          )
          .join(""),
        xfs: [0, 1, 2]
          .map(
            (f) => `<xf numFmtId="0" fontId="0" fillId="${f}" borderId="0"/>`
          )
          .join(""),
      },
    })
  );
  const bg = (key) => cells.get(key)?.bg;
  assert.deepEqual(
    [
      "0_0",
      "0_1",
      "0_2",
      "1_0",
      "1_1",
      "1_2",
      "2_0",
      "2_1",
      "50_1",
      "50_20",
    ].map(bg),
    [
      undefined,
      "#111111",
      undefined,
      "#222222",
      "#222222",
      undefined,
      undefined,
      "#111111",
      "#111111",
      "#111111",
    ]
  );
});

test("rows a file leaves out are hidden when its sheet says so", async () => {
  const { config } = await importSheet({
    sheet:
      '<sheetFormatPr defaultRowHeight="15" zeroHeight="1"/><sheetData><row r="1"/><row r="3"><c r="A3"><v>1</v></c></row></sheetData>',
  });
  assert.equal(config.rowhidden[0], undefined);
  assert.equal(config.rowhidden[1], 0);
  assert.equal(config.rowhidden[2], undefined);
  assert.equal(config.rowhidden[83], 0);
});

test("booleans keep their number format, times of a date rule their hours", async () => {
  const sheet = await importSheet({
    sheet: `${row('<c r="A1" s="1" t="b"><v>1</v></c>')}<dataValidations><dataValidation type="date" operator="lessThan" sqref="B1"><formula1>45292.5</formula1></dataValidation><dataValidation sqref="C1" showInputMessage="1" promptTitle="T" prompt="Read"/><dataValidation sqref="D1" allowBlank="1"/></dataValidations>`,
    styles: { xfs: '<xf/><xf numFmtId="10" fontId="0"/>' },
  });
  const [a1] = [cellMap(sheet).get("0_0")];
  assert.deepEqual(
    [a1.v, a1.m, a1.ct],
    [true, "TRUE", { fa: "0.00%", t: "b" }]
  );
  const check = ({ dataVerification: rules }) => {
    assert.equal(rules["0_1"].value1, "2024-01-01 12:00:00");
    assert.equal(rules["0_2"].type, "any");
    assert.equal(rules["0_2"].hintTitle, "T");
    assert.equal(rules["0_2"].hintValue, "Read");
    assert.equal(rules["0_3"], undefined);
  };
  check(sheet);
  check((await importXlsx(await exportToXlsx([sheet]))).sheets[0]);
});

test("relative links start at the hyperlink base of the document", async () => {
  const sheet = await importSheet({
    sheet: `${row('<c r="A1"><v>1</v></c><c r="B1"><v>1</v></c>')}<hyperlinks><hyperlink ref="A1" r:id="r1"/><hyperlink ref="B1" r:id="r2"/></hyperlinks>`,
    rels: ["docs/a.html", "mailto:x@example.com"]
      .map(
        (target, i) =>
          `<Relationship Id="r${i + 1}" Type="${REL}/hyperlink" Target="${target}" TargetMode="External"/>`
      )
      .join(""),
    parts: {
      "docProps/app.xml":
        "<Properties><HyperlinkBase>https://example.com/base</HyperlinkBase></Properties>",
    },
  });
  assert.equal(
    sheet.hyperlink["0_0"].linkAddress,
    "https://example.com/base/docs/a.html"
  );
  assert.equal(sheet.hyperlink["0_1"].linkAddress, "mailto:x@example.com");
});

test("What-If data tables come back", async () => {
  const cells = (r, cs) => `<row r="${r}">${cs}</row>`;
  const v = (ref, value, f = "") => `<c r="${ref}">${f}<v>${value}</v></c>`;
  const sheet = await importSheet({
    sheet: `<sheetData>${cells(1, v("A1", 1) + v("B1", 2))}${cells(3, v("A3", 3, "<f>A1+B1</f>") + v("B3", 5))}${cells(4, v("A4", 7) + v("B4", 12, '<f t="dataTable" ref="B4:B5" dt2D="1" dtr="1" r1="A1" r2="B1"/>'))}${cells(5, v("A5", 8) + v("B5", 13) + v("D5", 3, "<f>A1+B1</f>"))}${cells(6, v("C6", 4) + v("D6", 6, '<f t="dataTable" ref="D6:D6" dt2D="0" dtr="0" r1="A1"/>'))}</sheetData>`,
  });
  const check = ({ dataTables }) =>
    assert.deepEqual(
      dataTables.map(({ id, ...table }) => table),
      [
        {
          range: { row: [2, 4], column: [0, 1] },
          rowInput: { r: 0, c: 0 },
          colInput: { r: 0, c: 1 },
        },
        {
          range: { row: [4, 5], column: [2, 3] },
          rowInput: null,
          colInput: { r: 0, c: 0 },
        },
      ]
    );
  check(sheet);
  const again = (await importXlsx(await exportToXlsx([sheet]))).sheets[0];
  check(again);
  assert.equal(cellMap(again).get("3_1").v, 12);
});

const styledTable = (styleInfo) => ({
  sheet: `<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>a</t></is></c><c r="B1" s="1" t="inlineStr"><is><t>b</t></is></c></row><row r="2"><c r="A2" s="2"><v>1</v></c><c r="B2"><v>1</v></c></row><row r="3"><c r="A3" s="1"><v>1</v></c><c r="B3"><v>1</v></c></row></sheetData><tableParts><tablePart r:id="t1"/></tableParts>`,
  rels: `<Relationship Id="t1" Type="${REL}/table" Target="../tables/table1.xml"/>`,
  styles: {
    fonts:
      '<font><sz val="11"/><color theme="1"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>',
    fills:
      '<fill><patternFill patternType="none"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFA5A5A5"/></patternFill></fill>',
    xfs: '<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="1" fillId="1" borderId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0"/>',
  },
  parts: {
    "xl/tables/table1.xml": `<table ${NS} id="1" name="T" displayName="T" ref="A1:B3"><autoFilter ref="A1:B3"/><tableColumns count="2"><tableColumn id="1" name="a"/><tableColumn id="2" name="b"/></tableColumns>${styleInfo}</table>`,
  },
});

test("a table is drawn below the formats of its cells", async () => {
  const cells = cellMap(
    await importSheet(
      styledTable(
        '<tableStyleInfo name="TableStyleMedium10" showRowStripes="1"/>'
      )
    )
  );
  const look = (key) => {
    const { bg, fc, bl } = cells.get(key);
    return [bg, fc?.toUpperCase(), bl];
  };
  // Medium 10 has accent 2, as Medium 3 does
  assert.deepEqual(look("0_0"), ["#ED7D31", "#FFFFFF", 1]);
  assert.deepEqual(look("0_1"), ["#A5A5A5", "#FFFFFF", 1]);
  assert.deepEqual(look("1_0"), ["#FCE4D6", "#FFFFFF", 1]);
  assert.deepEqual(look("2_0"), ["#A5A5A5", "#FFFFFF", 1]);
  assert.equal(cells.get("2_1").bg, undefined);
});

test("a table without a style stays without one", async () => {
  const sheet = await importSheet(styledTable(""));
  const plain = (read) => {
    const cell = cellMap(read).get("0_0");
    assert.equal(cell.bg, undefined);
    assert.ok(!cell.bl);
  };
  plain(sheet);
  const bytes = await exportToXlsx([sheet]);
  assert.doesNotMatch(
    await zipText(bytes, "xl/tables/table1.xml"),
    /TableStyleMedium/
  );
  plain((await importXlsx(bytes)).sheets[0]);
});

test("page breaks between subtotal groups are exported", async () => {
  const bytes = await exportToXlsx([
    { name: "S", celldata: [], config: { rowPageBreaks: [4] } },
  ]);
  assert.match(
    await zipText(bytes, "xl/worksheets/sheet1.xml"),
    /<rowBreaks[^>]*><brk id="4"/
  );
});

test("the workbook opens on its active sheet", async () => {
  const view = (selected) =>
    `<sheetViews><sheetView ${selected ? 'tabSelected="1" ' : ""}workbookViewId="0"/></sheetViews><sheetData/>`;
  const { sheets } = await importBook({
    sheets: [
      ["A", view(true)],
      ["B", view(true)],
      ["C", view(false)],
    ],
    workbookPr: '<bookViews><workbookView activeTab="1"/></bookViews>',
  });
  assert.deepEqual(
    sheets.map(({ status }) => status),
    ["0", "1", "0"]
  );
});

test("ignored errors of a cell come back", async () => {
  const sheet = await importSheet({
    sheet: `${row('<c r="A1" t="inlineStr"><is><t>1</t></is></c><c r="B1" t="inlineStr"><is><t>2</t></is></c><c r="C1"><f>1/0</f><v>1</v></c>')}<ignoredErrors><ignoredError sqref="A1:B1048576" numberStoredAsText="1"/><ignoredError sqref="B1 C1" evalError="1" formulaRange="1"/></ignoredErrors>`,
  });
  const check = (read) =>
    assert.deepEqual(
      ["0_0", "0_1", "0_2"].map((key) => cellMap(read).get(key).ie),
      [
        ["numberAsText"],
        ["evaluationError", "omitsCells", "numberAsText"],
        ["evaluationError", "omitsCells"],
      ]
    );
  check(sheet);
  check((await importXlsx(await exportToXlsx([sheet]))).sheets[0]);
});

test("notes keep a place and size of their own", async () => {
  const cell = (r, box) => ({
    r,
    c: 1,
    v: {
      v: r,
      m: String(r),
      ct: { fa: "General", t: "n" },
      ps: {
        left: null,
        top: null,
        width: null,
        height: null,
        value: `n${r}`,
        isShow: false,
        ...box,
      },
    },
  });
  const box = { left: 400, top: 300, width: 250, height: 160 };
  const bytes = await exportToXlsx([
    {
      name: "S",
      defaultRowHeight: 20,
      celldata: [cell(2, {}), cell(5, box), cell(9, { width: 300 })],
    },
  ]);
  const cells = cellMap((await importXlsx(bytes)).sheets[0]);
  const read = (key) => {
    const { left, top, width, height } = cells.get(key).ps;
    return { left, top, width, height };
  };
  const none = { left: null, top: null, width: null, height: null };
  assert.deepEqual(read("2_1"), none);
  assert.deepEqual(read("5_1"), box);
  assert.deepEqual(read("9_1"), { ...none, width: 300 });
});

test("a table over the whole grid is exported", async () => {
  const sheet = await quickly(
    tableBook(
      "A1:XFD1048576",
      16384,
      '<filterColumn colId="0"><filters><filter val="1"/></filters></filterColumn>',
      LAST_CELL
    )
  );
  const start = performance.now();
  const bytes = await exportToXlsx([sheet]);
  assert.ok(performance.now() - start < 4 * LIMIT_MS);
  assert.match(
    await zipText(bytes, "xl/tables/table1.xml"),
    /ref="A1:XFD1048576"/
  );
});

test("a preserved workbook keeps what was done to a note", async () => {
  const note = (r, box) => ({
    r,
    c: 1,
    v: {
      v: r,
      m: String(r),
      ct: { fa: "General", t: "n" },
      ps: {
        left: null,
        top: null,
        width: null,
        height: null,
        value: "n",
        isShow: false,
        ...box,
      },
    },
  });
  const read = await importXlsx(
    await exportToXlsx([
      {
        name: "S",
        defaultRowHeight: 20,
        celldata: [note(2, {}), note(5, { isShow: true }), note(9, {})],
      },
    ])
  );
  const cells = cellMap(read.sheets[0]);
  const box = { left: 400, top: 300, width: 300, height: 200 };
  Object.assign(cells.get("2_1").ps, box, { isShow: true });
  cells.get("5_1").ps.isShow = false;
  const again = cellMap(
    (
      await importXlsx(
        await exportToXlsx(read.sheets, { preservation: read.preservation })
      )
    ).sheets[0]
  );
  const look = (key) => {
    const { value, ...rest } = again.get(key).ps;
    return rest;
  };
  const none = { left: null, top: null, width: null, height: null };
  assert.deepEqual(look("2_1"), { ...box, isShow: true });
  assert.deepEqual(look("5_1"), { ...none, isShow: false });
  assert.deepEqual(look("9_1"), { ...none, isShow: false });
});

test("a preserved workbook keeps its default sizes", async () => {
  const read = await importXlsx(
    await exportToXlsx([
      {
        name: "S",
        defaultRowHeight: 26,
        defaultColWidth: 100,
        celldata: [
          { r: 0, c: 0, v: { v: 1, m: "1", ct: { fa: "General", t: "n" } } },
        ],
      },
    ])
  );
  // Excel writes the attribute of an extension there
  const zip = await JSZip.loadAsync(
    Buffer.from(read.preservation.source, "base64")
  );
  const path = "xl/worksheets/sheet1.xml";
  const xml = await zip.file(path).async("string");
  zip.file(
    path,
    xml
      .replace(
        "<worksheet ",
        '<worksheet xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x14ac" '
      )
      .replace("<sheetFormatPr ", '<sheetFormatPr x14ac:dyDescent="0.25" ')
  );
  const { sheets, preservation } = await importXlsx(
    await zip.generateAsync({ type: "nodebuffer" })
  );
  const saved = async () => {
    const bytes = await exportToXlsx(sheets, { preservation });
    const [sheet] = (await importXlsx(bytes)).sheets;
    return [sheet.defaultColWidth, sheet.defaultRowHeight];
  };
  assert.deepEqual(await saved(), [100, 26]);
  cellMap(sheets[0]).get("0_0").v = 2;
  sheets[0].defaultColWidth = 120;
  assert.deepEqual(await saved(), [120, 26]);
});

test("short dates follow the regional settings after a round trip", async () => {
  const formats = [
    ["m/d/yyyy", 14, "m/d/yyyy"],
    ["m/d/yyyy h:mm", 22, "m/d/yyyy h:mm"],
    // of a fixed form
    ["mm-dd-yy", null, "mm\\-dd\\-yy"],
    ["m/d/yy h:mm", null, "m/d/yy\\ h:mm"],
    ["yyyy-mm-dd", null, "yyyy-mm-dd"],
  ];
  const bytes = await exportToXlsx([
    {
      name: "S",
      celldata: formats.map(([fa], r) => ({
        r,
        c: 0,
        v: { v: 36585, m: "36585", ct: { fa, t: "d" } },
      })),
      luckysheet_conditionformat_save: [
        {
          type: "default",
          cellrange: [{ row: [0, 0], column: [0, 0] }],
          format: { numberFormat: "m/d/yyyy" },
          conditionName: "greaterThan",
          conditionRange: [],
          conditionValue: ["1"],
        },
      ],
    },
  ]);
  const styles = await zipText(bytes, "xl/styles.xml");
  const sheet = await zipText(bytes, "xl/worksheets/sheet1.xml");
  const ids = Array.from(
    /<cellXfs[^]*?<\/cellXfs>/
      .exec(styles)[0]
      .matchAll(/<xf numFmtId="(\d+)"/g),
    ([, id]) => Number(id)
  );
  const cells = cellMap((await importXlsx(bytes)).sheets[0]);
  formats.forEach(([, builtIn, read], r) => {
    const id = ids[new RegExp(`<c r="A${r + 1}" s="(\\d+)"`).exec(sheet)[1]];
    if (builtIn) assert.equal(id, builtIn);
    else assert.ok(id >= 164);
    assert.equal(cells.get(`${r}_0`).ct.fa, read);
  });
  // the format of a condition states its code
  assert.match(styles, /<dxf>[^]*formatCode="m\/d\/yyyy"/);
});

test("a preserved workbook keeps its dialog sheets", async () => {
  const cell = [
    { r: 0, c: 0, v: { v: 1, m: "1", ct: { fa: "General", t: "n" } } },
  ];
  const zip = await JSZip.loadAsync(
    await exportToXlsx(
      ["First", "Dialog", "Last"].map((name) => ({ name, celldata: cell }))
    )
  );
  const dialog = `<dialogsheet ${NS}><sheetViews><sheetView showRowColHeaders="0" workbookViewId="0"/></sheetViews><sheetProtection sheet="1"/></dialogsheet>`;
  const edit = async (path, from, to) => {
    const xml = await zip.file(path).async("string");
    assert.ok(xml.includes(from), path);
    zip.file(path, xml.replace(from, to));
  };
  await edit(
    "xl/_rels/workbook.xml.rels",
    'relationships/worksheet" Target="worksheets/sheet2.xml"',
    'relationships/dialogsheet" Target="dialogsheets/sheet1.xml"'
  );
  await edit(
    "[Content_Types].xml",
    `PartName="/xl/worksheets/sheet2.xml" ContentType="${TYPE}.worksheet+xml"`,
    `PartName="/xl/dialogsheets/sheet1.xml" ContentType="${TYPE}.dialogsheet+xml"`
  );
  zip.remove("xl/worksheets/sheet2.xml");
  zip.file("xl/dialogsheets/sheet1.xml", dialog);
  const { sheets, preservation } = await importXlsx(
    await zip.generateAsync({ type: "nodebuffer" })
  );
  assert.deepEqual(
    sheets.map(({ name }) => name),
    ["First", "Last"]
  );
  cellMap(sheets[1]).get("0_0").v = 2;
  const bytes = await exportToXlsx(sheets, { preservation });
  assert.equal(await zipText(bytes, "xl/dialogsheets/sheet1.xml"), dialog);
  assert.deepEqual(
    Array.from(
      (await zipText(bytes, "xl/workbook.xml")).matchAll(
        /<sheet name="(\w+)"/g
      ),
      ([, name]) => name
    ),
    ["First", "Dialog", "Last"]
  );
  assert.equal(cellMap((await importXlsx(bytes)).sheets[1]).get("0_0").v, 2);
});

test("a validation is read from the top left cell of all its ranges", async () => {
  const sheet = await importSheet({
    sheet:
      '<sheetData/><dataValidations><dataValidation type="custom" sqref="H62:H68 H26:H27"><formula1>MOD($H26,$F26)=0</formula1></dataValidation><dataValidation type="custom" sqref="B5 D2"><formula1>B2&gt;0</formula1></dataValidation></dataValidations>',
  });
  const check = (rules) => {
    assert.deepEqual(rules["61_7"].anchor, { r: 25, c: 7 });
    assert.deepEqual(rules["25_7"].anchor, { r: 25, c: 7 });
    assert.deepEqual(rules["4_1"].anchor, { r: 1, c: 1 });
  };
  check(sheet.dataVerification);
  // the export shifts the formula to the first cell of each range
  const xml = await zipText(
    await exportToXlsx([sheet]),
    "xl/worksheets/sheet1.xml"
  );
  assert.match(xml, /sqref="H62:H68"[^>]*><formula1>MOD\(\$H62,\$F62\)=0</);
  assert.match(xml, /sqref="H26:H27"[^>]*><formula1>MOD\(\$H26,\$F26\)=0</);
});
