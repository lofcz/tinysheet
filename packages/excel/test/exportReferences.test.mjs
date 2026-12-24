// Names, sheets, formulas, links and formats Excel would repair a file for.
import test from "node:test";
import assert from "node:assert/strict";
import { exportToXlsx, fromExcelFormula } from "../dist/index.js";
import {
  cellMap,
  importXlsx,
  patchZip,
  readWorkbook,
  roundTrip,
  zipText,
} from "./helpers.mjs";

const SHEET1 = "xl/worksheets/sheet1.xml";
const cell = (r, c, v, extra = {}) => ({
  r,
  c,
  v: {
    v,
    m: String(v),
    ct: { fa: "General", t: typeof v === "number" ? "n" : "g" },
    ...extra,
  },
});
const formula = (r, c, f, v) => cell(r, c, v, { f });
const names = (xml) =>
  [...xml.matchAll(/<definedName ([^>]*)>([^<]*)</g)].map((m) => [m[1], m[2]]);

test("names keep their comment and stay hidden", async () => {
  const definedNames = [
    { name: "Rate", refersTo: "=0.2", comment: 'VAT "2026"' },
    { name: "Secret", refersTo: "=S!$A$1", hidden: true, local: true },
  ];
  const { result } = await roundTrip([
    { name: "S", celldata: [cell(0, 0, 1)], definedNames },
  ]);
  assert.deepEqual(result.sheets[0].definedNames, definedNames);
});

test("names Excel refuses are left out", async () => {
  const bytes = await exportToXlsx([
    {
      name: "S",
      celldata: [cell(0, 0, "h"), cell(1, 0, 1)],
      tables: [
        {
          name: "Orders",
          range: { row: [0, 1], column: [0, 0] },
          columns: [{ name: "h" }],
        },
      ],
      definedNames: [
        "Fine.Name",
        "two words",
        "1st",
        "A1",
        "R1C1",
        "TRUE",
        "orders",
        "_xlnm.Print_Titles",
        "x".repeat(256),
      ]
        .map((name) => ({ name, refersTo: "=1" }))
        .concat([
          { name: "Gone", refersTo: "=Missing!$A$1" },
          { name: "Fine.name", refersTo: "=2" },
        ]),
    },
  ]);
  assert.deepEqual(names(await zipText(bytes, "xl/workbook.xml")), [
    ['name="Fine.Name"', "1"],
  ]);
});

test("a workbook with tens of thousands of names is exported", async () => {
  const definedNames = Array.from({ length: 30000 }, (_, i) => ({
    name: `Name_${i}`,
    refersTo: i % 3 ? `=S!$A$${i + 1}` : "=#REF!",
  }));
  definedNames.push({ name: "Total", refersTo: "=SUM(S!$A$1:$A$3)" });
  const started = Date.now();
  const bytes = await exportToXlsx([
    { name: "S", celldata: [cell(0, 0, 1)], definedNames },
  ]);
  assert.ok(Date.now() - started < 10000, `${Date.now() - started} ms`);
  const written = names(await zipText(bytes, "xl/workbook.xml"));
  assert.equal(written.length, 30001);
  assert.equal((await importXlsx(bytes)).sheets[0].definedNames.length, 30001);
});

test("references follow a sheet that cannot keep its name", async () => {
  const long = "A sheet name longer than Excel's 31 characters";
  const sheets = [
    {
      name: "a_b",
      celldata: [
        formula(0, 0, "='a/b'!A1+a_b!B1", 3),
        formula(1, 0, `='${long.replace("'", "''")}'!A1`, 5),
        cell(0, 1, 1),
      ],
      hyperlink: { "0_1": { linkType: "cellrange", linkAddress: "'a/b'!A1" } },
      definedNames: [{ name: "Two", refersTo: "='a/b'!$A$1" }],
    },
    { name: "a/b", celldata: [cell(0, 0, 2)] },
    { name: long, celldata: [cell(0, 0, 5)] },
  ];
  const before = JSON.stringify(sheets);
  const { result } = await roundTrip(sheets);
  assert.equal(JSON.stringify(sheets), before);
  const [first, second, third] = result.sheets;
  assert.deepEqual(
    [first.name, second.name, third.name],
    ["a_b", "a_b (2)", "A sheet name longer than Excel'"].map((name, i) =>
      i === 2 ? third.name : name
    )
  );
  assert.ok(third.name.length <= 31 && !third.name.endsWith("'"));
  const cells = cellMap(first);
  assert.equal(cells.get("0_0").f, "='a_b (2)'!A1+a_b!B1");
  assert.equal(cells.get("1_0").f, `='${third.name}'!A1`);
  assert.equal(first.hyperlink["0_1"].linkAddress, "'a_b (2)'!A1");
  assert.equal(first.definedNames[0].refersTo, "='a_b (2)'!$A$1");
});

test("formulas reading what the file does not have become their values", async () => {
  const bytes = await exportToXlsx(
    [
      {
        name: "S",
        celldata: [
          formula(0, 0, "=Hidden!A1*2", 14),
          formula(1, 0, "=Missing!A1", "#REF!"),
          formula(2, 0, "='[b.xlsx]S'!A1", 7),
          formula(3, 0, "=1+", "#ERROR!"),
          formula(4, 0, '="Hidden!A1"', "Hidden!A1"),
        ],
      },
      { name: "Hidden", hide: 1, celldata: [cell(0, 0, 7)] },
    ],
    { skipHiddenSheets: true }
  );
  const sheet = (await readWorkbook(bytes)).worksheets[0];
  const value = (ref) => sheet.getCell(ref).value;
  assert.equal(value("A1"), 14);
  assert.deepEqual(value("A2"), { error: "#REF!" });
  assert.equal(value("A3"), 7);
  assert.equal(value("A4"), "=1+");
  assert.equal(sheet.getCell("A4").quotePrefix, true);
  assert.equal(value("A5").formula, '"Hidden!A1"');
});

test("rules reading what the file does not have are left out", async () => {
  const rule = (conditionValue) => ({
    type: "default",
    conditionName: "formula",
    conditionRange: [],
    conditionValue,
    cellrange: [{ row: [0, 1], column: [0, 0] }],
    format: { textColor: "#ff0000" },
  });
  const validation = (value1) => ({
    type: "custom",
    type2: "",
    value1,
    value2: "",
    prohibitInput: true,
  });
  const xml = await zipText(
    await exportToXlsx([
      {
        name: "S",
        celldata: [cell(0, 0, 1)],
        luckysheet_conditionformat_save: [
          rule(["=Missing!A1>1"]),
          rule(["=S!A1>1"]),
          rule(["="]),
        ],
        dataVerification: {
          "0_0": validation("=Missing!A1>1"),
          "1_0": validation("=S!A1>1"),
        },
      },
    ]),
    SHEET1
  );
  assert.doesNotMatch(xml, /Missing/);
  assert.equal(xml.match(/<cfRule /g).length, 1);
  assert.equal(xml.match(/<dataValidation /g).length, 1);
});

test("text constants over 255 characters are written in parts", async () => {
  const long = `${"a".repeat(254)}"${"b".repeat(100)}`;
  const typed = `=LEN("${long.replace(/"/g, '""')}")`;
  const xml = await zipText(
    await exportToXlsx([{ name: "S", celldata: [formula(0, 0, typed, 355)] }]),
    SHEET1
  );
  const written = /<f>([^<]*)<\/f>/.exec(xml)[1].replace(/&quot;/g, '"');
  assert.equal(
    written,
    `LEN(("${"a".repeat(254)}"""&amp;"${"b".repeat(100)}"))`
  );
});

test("a link leaves its cell the number or rich text it is", async () => {
  const link = { linkType: "webpage", linkAddress: "https://example.com/" };
  const { bytes, result } = await roundTrip([
    {
      name: "S",
      celldata: [
        cell(0, 0, 42, { ct: { fa: "0.00", t: "n" }, m: "42.00" }),
        {
          r: 1,
          c: 0,
          v: {
            ct: {
              fa: "General",
              t: "inlineStr",
              s: [{ v: "bold", bl: 1 }, { v: " plain" }],
            },
          },
        },
        {
          r: 2,
          c: 0,
          v: { v: true, m: "TRUE", ct: { fa: "General", t: "b" } },
        },
      ],
      hyperlink: { "0_0": link, "1_0": link, "2_0": link },
    },
  ]);
  const xml = await zipText(bytes, SHEET1);
  assert.match(xml, /<c r="A1"[^>]*><v>42<\/v>/);
  assert.match(xml, /<c r="A3"[^>]* t="b"/);
  const cells = cellMap(result.sheets[0]);
  assert.equal(cells.get("0_0").v, 42);
  assert.equal(cells.get("1_0").ct.s[0].bl, 1);
  assert.deepEqual(Object.keys(result.sheets[0].hyperlink), [
    "0_0",
    "1_0",
    "2_0",
  ]);
});

test("a sheet has at most 65,530 links", async () => {
  const hyperlink = {};
  for (let r = 0; r < 65540; r += 1)
    hyperlink[`${r}_0`] = { linkType: "cellrange", linkAddress: "S!A1" };
  const xml = await zipText(
    await exportToXlsx([{ name: "S", celldata: [cell(0, 0, 1)], hyperlink }]),
    SHEET1
  );
  assert.equal(xml.match(/<hyperlink /g).length, 65530);
});

test("a text that looks like a number or a formula stays a text", async () => {
  const text = (r, v, fa = "General") =>
    cell(r, 0, v, { qp: 1, ct: { fa, t: "s" } });
  const { bytes, result } = await roundTrip([
    {
      name: "S",
      celldata: [
        text(0, "007"),
        text(1, "=1+1"),
        text(2, "word"),
        text(3, "007", "@"),
        text(4, "12/5/2024"),
      ],
    },
  ]);
  const sheet = (await readWorkbook(bytes)).worksheets[0];
  const refs = ["A1", "A2", "A3", "A4", "A5"];
  assert.deepEqual(
    refs.map((ref) => sheet.getCell(ref).value),
    ["007", "=1+1", "word", "007", "12/5/2024"]
  );
  assert.deepEqual(
    refs.map((ref) => !!sheet.getCell(ref).quotePrefix),
    [true, true, false, false, true]
  );
  assert.equal(cellMap(result.sheets[0]).get("0_0").qp, 1);
});

test("number formats Excel cannot read are quoted or left out", async () => {
  const format = (r, fa) => cell(r, 0, 5, { ct: { fa, t: "n" } });
  const book = await readWorkbook(
    await exportToXlsx([
      {
        name: "S",
        celldata: [
          format(0, "0.0 kg"),
          format(1, "0;0;0;0;0"),
          format(2, '[$-405]d. mmmm yyyy "r."'),
          format(3, `"${"x".repeat(260)}"0`),
        ],
      },
    ])
  );
  const formats = ["A1", "A2", "A3", "A4"].map(
    (ref) => book.worksheets[0].getCell(ref).numFmt
  );
  assert.equal(formats[0], "0.0 \\k\\g");
  assert.equal(formats[2], '[$-405]d. mmmm yyyy "r."');
  [formats[1], formats[3]].forEach((code) =>
    assert.ok(code === undefined || code === "General", code)
  );
});

test("text rules keep telling capitals from small letters", async () => {
  const rule = (type2, value1) => ({
    type: "text_content",
    type2,
    value1,
    value2: "",
    prohibitInput: true,
    hintShow: false,
    hintValue: "",
  });
  const long = `"&"${"x".repeat(300)}`;
  const { bytes, result } = await roundTrip([
    {
      name: "S",
      celldata: [cell(0, 0, "x")],
      dataVerification: {
        "0_0": rule("include", "a*"),
        "1_1": rule("exclude", 'say "hi"'),
        "2_2": rule("equal", "Abc"),
        "3_3": rule("include", long),
      },
    },
  ]);
  const sheet = (await readWorkbook(bytes)).worksheets[0];
  const written = (ref) => sheet.dataValidationAt(ref).formulae[0];
  assert.equal(written("A1"), 'ISNUMBER(FIND("a*",A1))');
  assert.equal(written("B2"), 'ISERROR(FIND("say ""hi""",B2))');
  assert.equal(written("C3"), 'EXACT(C3,"Abc")');
  const rules = result.sheets[0].dataVerification;
  assert.deepEqual(
    ["0_0", "1_1", "2_2", "3_3"].map((key) => [
      rules[key].type,
      rules[key].type2,
      rules[key].value1,
    ]),
    [
      ["text_content", "include", "a*"],
      ["text_content", "exclude", 'say "hi"'],
      ["text_content", "equal", "Abc"],
      ["text_content", "include", long],
    ]
  );
});

test("a rule about another cell or without regard to case stays a formula", async () => {
  const bytes = await patchZip(
    await exportToXlsx([{ name: "S", celldata: [cell(0, 0, "x")] }]),
    {
      [SHEET1]: (xml) =>
        xml.replace(
          "</sheetData>",
          '</sheetData><dataValidations count="2"><dataValidation type="custom" sqref="A1:A3"><formula1>ISNUMBER(SEARCH("x",A1))</formula1></dataValidation><dataValidation type="custom" sqref="B1"><formula1>ISNUMBER(FIND("x",A1))</formula1></dataValidation></dataValidations>'
        ),
    }
  );
  const rules = (await importXlsx(bytes)).sheets[0].dataVerification;
  assert.deepEqual(
    ["0_0", "0_1"].map((key) => [rules[key].type, rules[key].value1]),
    [
      ["custom", 'ISNUMBER(SEARCH("x",A1))'],
      ["custom", 'ISNUMBER(FIND("x",A1))'],
    ]
  );
});

test("a link on a cell without a text leaves it empty", async () => {
  const { bytes, result } = await roundTrip([
    {
      name: "S",
      celldata: [{ r: 0, c: 0, v: { bg: "#ff0000" } }],
      hyperlink: {
        "0_0": { linkType: "webpage", linkAddress: "mailto:a@example.com" },
      },
    },
  ]);
  assert.match(await zipText(bytes, SHEET1), /<c r="A1" s="\d+"\/>/);
  const [sheet] = result.sheets;
  assert.equal(cellMap(sheet).get("0_0")?.v, undefined);
  assert.equal(sheet.hyperlink["0_0"].linkAddress, "mailto:a@example.com");
});

test("a number under a style with quotePrefix stays a number", async () => {
  const { bytes } = await roundTrip([
    { name: "S", celldata: [cell(0, 0, 1, { qp: 1 })] },
  ]);
  assert.match(await zipText(bytes, SHEET1), /<c r="A1"[^>]*><v>1<\/v>/);
});

test("typed cells with an empty value are blank", async () => {
  const bytes = await patchZip(
    await exportToXlsx([{ name: "S", celldata: [cell(0, 0, "x")] }]),
    {
      [SHEET1]: (xml) =>
        xml.replace(
          /<sheetData>.*<\/sheetData>/s,
          '<sheetData><row r="1"><c r="A1" t="b"><v></v></c><c r="B1" t="e"><v/></c><c r="C1"><v></v></c><c r="D1" t="b"><v>0</v></c></row></sheetData>'
        ),
    }
  );
  const cells = cellMap((await importXlsx(bytes)).sheets[0]);
  assert.deepEqual(
    ["0_0", "0_1", "0_2", "0_3"].map((key) => cells.get(key)?.v),
    [undefined, undefined, undefined, false]
  );
});

test("sheet names LibreOffice leaves without quotes get them", () => {
  const cases = {
    "SUM(05_Data!$F$5:$F$9)": "=SUM('05_Data'!$F$5:$F$9)",
    "2024!A1+A1/7a.b!B2": "='2024'!A1+A1/'7a.b'!B2",
    "01_a:03_c!A1": "='01_a:03_c'!A1",
    // nothing to quote
    'Data5!A1&"5a!"&#DIV/0!': '=Data5!A1&"5a!"&#DIV/0!',
    "'5 a'!A1+T[5a!]+D_5!A1": "='5 a'!A1+T[5a!]+D_5!A1",
    "$A$5+Úterý5!A1": "=$A$5+Úterý5!A1",
  };
  for (const [stored, shown] of Object.entries(cases))
    assert.equal(fromExcelFormula(stored), shown);
});

test("notes without a text are kept", async () => {
  const note = { value: "", left: null, top: null, width: null, height: null };
  const { result } = await roundTrip([
    { name: "S", celldata: [cell(0, 0, "x", { ps: note }), cell(1, 0, "y")] },
  ]);
  const cells = cellMap(result.sheets[0]);
  assert.equal(cells.get("0_0").ps.value, "");
  assert.equal(cells.get("1_0").ps, undefined);
});

test("colour scales and data bars with bounds on another sheet are read", async () => {
  const x14 = (rule, sqref) =>
    `<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">${rule}<xm:sqref>${sqref}</xm:sqref></x14:conditionalFormatting>`;
  const bound = `<x14:cfvo type="formula"><xm:f>Data!$A$1</xm:f></x14:cfvo><x14:cfvo type="max"/>`;
  const bytes = await patchZip(
    await exportToXlsx([
      { name: "S", celldata: [cell(0, 0, 1)] },
      { name: "Data", celldata: [cell(0, 0, 1)] },
    ]),
    {
      [SHEET1]: (xml) =>
        xml.replace(
          "</worksheet>",
          `<extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings>${x14(
            `<x14:cfRule type="colorScale" priority="2" id="{1}"><x14:colorScale>${bound}<x14:color rgb="FFFF7128"/><x14:color rgb="FFFFEF9C"/></x14:colorScale></x14:cfRule>`,
            "A1:A3"
          )}${x14(
            `<x14:cfRule type="dataBar" priority="1" id="{2}"><x14:dataBar gradient="0">${bound}<x14:fillColor rgb="FF00FF00"/><x14:negativeFillColor rgb="FFFF0000"/></x14:dataBar></x14:cfRule>`,
            "B1:B3"
          )}</x14:conditionalFormattings></ext></extLst></worksheet>`
        ),
    }
  );
  const { sheets } = await importXlsx(bytes);
  const rules = (sheet) => {
    const [scale, bar] = sheet.luckysheet_conditionformat_save;
    return [
      scale.colorScale.stops.map((stop) => [stop.type, stop.value, stop.color]),
      [bar.dataBar.min, bar.format, bar.dataBar.gradient],
    ];
  };
  const expected = rules(sheets[0]);
  assert.deepEqual(expected[0], [
    ["formula", expected[0][0][1], "#FF7128"],
    ["max", undefined, "#FFEF9C"],
  ]);
  assert.match(String(expected[0][0][1]), /^=?Data!\$A\$1$/);
  assert.deepEqual(expected[1][1], ["#00FF00"]);
  assert.equal(expected[1][2], false);
  const again = await importXlsx(await exportToXlsx(sheets));
  assert.deepEqual(rules(again.sheets[0]), expected);
});
