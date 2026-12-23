// Written packages must be what Excel reads: well formed, in range and
// carrying the values of the sheet (ECMA-376, MS-OI29500, MS-XLSX).
import test from "node:test";
import assert from "node:assert/strict";
import { addRelationship, exportToXlsx, setTagAttr } from "../dist/index.js";
import { importXlsx, zipText } from "./helpers.mjs";

const SHEET1 = "xl/worksheets/sheet1.xml";

const cell = (r, c, v) => ({
  r,
  c,
  v: { v, m: String(v), ct: { fa: "General", t: "g" } },
});

const sheet = (extra = {}) => ({
  name: "S",
  celldata: [cell(0, 0, "x")],
  config: {},
  ...extra,
});

function tableSheet(values, table) {
  return sheet({
    celldata: values.map((v, r) => cell(r, 0, v)),
    tables: [
      {
        name: "Table1",
        range: { row: [0, values.length - 1], column: [0, 0] },
        columns: [{ name: values[0] }],
        ...table,
      },
    ],
  });
}

test("a table filter keeps values with $ and line breaks", async () => {
  const sheets = [
    tableSheet(["Price", "$100", "$1", "a\nb", "gone"], {
      filters: {
        0: { condition: { type: "values", hidden: ["gone"] } },
      },
    }),
  ];
  const xml = await zipText(await exportToXlsx(sheets), "xl/tables/table1.xml");
  assert.deepEqual(
    [...xml.matchAll(/<filter val="([^"]*)"/g)].map((m) => m[1]),
    ["$100", "$1", "a&#10;b"]
  );
  assert.equal(xml.match(/<table /g).length, 1);
});

test("slicer names, captions and drawings keep $ sequences", async () => {
  const bytes = await exportToXlsx([
    tableSheet(["Price", "1"], {
      slicers: [
        {
          name: "Slicer_$&",
          caption: "$& and $'",
          column: "Price",
          r: 1,
          c: 3,
        },
      ],
    }),
  ]);
  assert.match(
    await zipText(bytes, "xl/workbook.xml"),
    /<definedName name="Slicer_\$&amp;">/
  );
  const drawing = await zipText(bytes, "xl/drawings/drawing1.xml");
  assert.match(drawing, /name="\$&amp; and \$'"/);
  assert.equal(drawing.match(/<\/xdr:wsDr>/g).length, 1);
});

test("links to addresses and sheets with $ stay whole", async () => {
  const url = "https://example.com/?a=$&b=$'";
  const bytes = await exportToXlsx([
    sheet({
      name: "Cost$",
      hyperlink: {
        "3_0": { linkType: "webpage", linkAddress: url },
        "4_0": { linkType: "cellrange", linkAddress: "Cost$!B2" },
        "5_0": { linkType: "sheet", linkAddress: "Cost$" },
      },
    }),
  ]);
  const rels = await zipText(bytes, "xl/worksheets/_rels/sheet1.xml.rels");
  assert.match(rels, /Target="https:\/\/example\.com\/\?a=\$&amp;b=\$'"/);
  assert.equal(rels.match(/<\/Relationships>/g).length, 1);
  const xml = await zipText(bytes, SHEET1);
  assert.match(xml, /ref="A5" location="'Cost\$'!B2"/);
  assert.match(xml, /ref="A6" location="'Cost\$'!A1"/);
  const links = (await importXlsx(bytes)).sheets[0].hyperlink;
  assert.equal(links["3_0"].linkAddress, url);
});

test("package helpers insert text literally", () => {
  assert.equal(setTagAttr('<a b="1"/>', "b", "$1$&"), '<a b="$1$&amp;"/>');
  assert.equal(setTagAttr("<a/>", "b", "$1"), '<a b="$1"/>');
  const { xml } = addRelationship(null, "t", "x$'y", true);
  assert.match(xml, /Target="x\$'y"/);
  assert.equal(xml.match(/<\/Relationships>/g).length, 1);
});

test("only the current sheet is selected, also behind a hidden one", async () => {
  const selected = async (bytes, count) => {
    const out = [];
    for (let i = 1; i <= count; i += 1) {
      const xml = await zipText(bytes, `xl/worksheets/sheet${i}.xml`);
      if (/tabSelected="1"/.test(xml)) out.push(i - 1);
    }
    const workbook = await zipText(bytes, "xl/workbook.xml");
    const active = Number(/activeTab="(\d+)"/.exec(workbook)?.[1] ?? 0);
    return { active, selected: out };
  };
  const third = await exportToXlsx([
    sheet({ name: "A", status: 0 }),
    sheet({ name: "B", status: 0 }),
    sheet({ name: "C", status: 1 }),
  ]);
  assert.deepEqual(await selected(third, 3), { active: 2, selected: [2] });
  const hiddenFirst = await exportToXlsx([
    sheet({ name: "A", hide: 1, status: 1 }),
    sheet({ name: "B", status: 0 }),
  ]);
  assert.deepEqual(await selected(hiddenFirst, 2), {
    active: 1,
    selected: [1],
  });
});

async function validations(rules) {
  const bytes = await exportToXlsx([sheet({ dataVerification: rules })]);
  const xml = await zipText(bytes, SHEET1);
  return {
    bytes,
    rules: xml.match(/<dataValidation [\s\S]*?<\/dataValidation>/g) ?? [],
  };
}

test("date and time rules are written as serials", async () => {
  const { bytes, rules } = await validations({
    "0_0": {
      type: "date",
      type2: "between",
      value1: "2024-01-02",
      value2: "2024-02-03",
    },
    "1_0": { type: "date", type2: "laterThan", value1: "=TODAY()" },
    "2_0": { type: "time", type2: "earlierThan", value1: "12:30" },
  });
  // DATE(2024,1,2) = 45293, DATE(2024,2,3) = 45325, TIME(12,30,0) = 750/1440
  assert.match(rules[0], /<formula1>45293<\/formula1><formula2>45325</);
  assert.match(
    rules[1],
    /type="date" .*operator="greaterThan".*<formula1>TODAY\(\)</
  );
  assert.match(rules[2], /type="time"/);
  assert.equal(Number(/<formula1>(.*?)</.exec(rules[2])[1]), 750 / 1440);
  const back = (await importXlsx(bytes)).sheets[0].dataVerification["0_0"];
  assert.equal(back.value1, "2024-01-02");
  assert.equal(back.value2, "2024-02-03");
});

test("rules Excel would reject are not written", async () => {
  const { rules } = await validations({
    "0_0": { type: "dropdown", value1: "item,".repeat(60) },
    "1_0": { type: "number", type2: "between", value1: "1", value2: "" },
    "2_0": { type: "number", type2: "between", value1: "", value2: "5" },
    "3_0": { type: "dropdown", value1: "x".repeat(255) },
  });
  assert.equal(rules.length, 1);
  assert.match(rules[0], /sqref="A4/);
});

test("rule messages keep to Office's limits", async () => {
  const { rules } = await validations({
    "0_0": {
      type: "number",
      type2: "moreThanThe",
      value1: "1",
      prohibitInput: true,
      hintShow: true,
      hintTitle: "t".repeat(40),
      hintValue: `${"m".repeat(254)}😀`,
      errorTitle: "e".repeat(40),
      errorMessage: "x".repeat(300),
    },
  });
  const length = (name) =>
    new RegExp(` ${name}="([^"]*)"`).exec(rules[0])[1].length;
  assert.equal(length("promptTitle"), 32);
  assert.equal(length("prompt"), 254);
  assert.equal(length("errorTitle"), 32);
  assert.equal(length("error"), 224);
});

test("rule formulas are stored in the file's spelling", async () => {
  const { bytes, rules } = await validations({
    "0_0": { type: "dropdown", value1: "=B1#" },
    "1_0": { type: "custom", value1: "=LET(a,A2,a>1)" },
  });
  assert.match(rules[0], /<formula1>_xlfn\.ANCHORARRAY\(B1\)</);
  assert.match(rules[1], /<formula1>_xlfn\.LET\(_xlpm\.a,A2,_xlpm\.a&gt;1\)</);
  assert.ok((await importXlsx(bytes)).sheets[0].dataVerification["1_0"]);
});

test("characters XML forbids do not stop an export", async () => {
  const bad = "a\u0001\ud800b";
  const bytes = await exportToXlsx([
    sheet({
      name: bad,
      celldata: [
        cell(0, 0, bad),
        { r: 1, c: 0, v: { f: `="${bad}"`, v: bad, ct: { fa: `0"${bad}"` } } },
        { r: 2, c: 0, v: { v: 1, ff: bad, ct: { fa: "General", t: "n" } } },
      ],
      hyperlink: {
        "0_0": { linkType: "webpage", linkAddress: bad, linkTooltip: bad },
        "5_0": { linkType: "webpage", linkAddress: bad, linkTooltip: bad },
      },
      dataVerification: { "0_1": { type: "dropdown", value1: bad } },
      luckysheet_conditionformat_save: [
        {
          type: "default",
          cellrange: [{ row: [0, 3], column: [0, 0] }],
          conditionName: "textContains",
          conditionValue: [bad],
          format: { textColor: "#ff0000" },
        },
      ],
      definedNames: [{ name: "n", refersTo: `="${bad}"` }],
      threadedComments: [
        {
          id: "t",
          r: 0,
          c: 0,
          author: { id: "u", name: bad },
          created: "2024-01-01T00:00:00Z",
          text: bad,
        },
      ],
    }),
  ]);
  assert.match(await zipText(bytes, "xl/workbook.xml"), /<sheet name="ab"/);
  const xml = await zipText(bytes, SHEET1);
  assert.match(xml, /<f>"ab"<\/f>/);
  const [imported] = (await importXlsx(bytes)).sheets;
  // the cell text itself is kept, through Excel's _xHHHH_ escapes
  assert.equal(imported.celldata.find((x) => x.r === 0).v.v, bad);
});

test("sheet names follow Excel's rules after they were cut", async () => {
  const names = [
    `${"a".repeat(30)}'bc`,
    `${"b".repeat(30)}😀`,
    "History",
    "''",
    "x".repeat(40),
    "X".repeat(31),
  ];
  const workbook = await zipText(
    await exportToXlsx(names.map((name) => sheet({ name }))),
    "xl/workbook.xml"
  );
  assert.deepEqual(
    [...workbook.matchAll(/<sheet name="([^"]*)"/g)].map((m) => m[1]),
    [
      "a".repeat(30),
      "b".repeat(30),
      "History_",
      "Sheet",
      "x".repeat(31),
      `${"X".repeat(27)} (2)`,
    ]
  );
});

const PNG =
  "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";

test("pictures are anchored at the cell they lie on", async () => {
  // columns: A 200 px, others 73; rows: 2 60 px, 4 hidden, others 19; every
  // cell is followed by a 1 px grid line
  const expected = [
    [0, 0, [0, 0, 0, 0]],
    [100, 100, [0, 100, 2, 19]],
    [1000, 2000, [11, 59, 98, 19]],
    [7000, 9000, [92, 65, 448, 19]],
  ];
  const bytes = await exportToXlsx([
    sheet({
      images: expected.map(([left, top], i) => ({
        id: `i${i}`,
        src: PNG,
        left,
        top,
        width: 50,
        height: 40,
      })),
      config: { columnlen: { 0: 200 }, rowlen: { 1: 60 }, rowhidden: { 3: 0 } },
    }),
  ]);
  const xml = await zipText(bytes, "xl/drawings/drawing1.xml");
  const anchors = [...xml.matchAll(/<xdr:from>(.*?)<\/xdr:from>/gs)].map((m) =>
    ["col", "colOff", "row", "rowOff"].map((tag) => {
      const value = Number(new RegExp(`<xdr:${tag}>(\\d+)<`).exec(m[1])[1]);
      return tag.endsWith("Off") ? value / 9525 : value;
    })
  );
  assert.deepEqual(
    anchors,
    expected.map((x) => x[2])
  );
  const { images } = (await importXlsx(bytes)).sheets[0];
  images.forEach((image) => {
    assert.ok(Math.abs(image.width - 50) < 0.01);
    assert.ok(Math.abs(image.height - 40) < 0.01);
  });
});

test("a damaged picture is left out, the rest is exported", async () => {
  const picture = { left: 5, top: 5, width: 10, height: 10 };
  const bytes = await exportToXlsx([
    sheet({
      celldata: [
        cell(0, 0, "x"),
        { r: 1, c: 0, v: { img: { src: "data:image/png;base64,@@@" } } },
      ],
      images: [
        { id: "a", src: "data:image/png;base64,@@@", ...picture },
        { id: "b", src: PNG, ...picture, left: undefined },
        { id: "c", src: "data:image/webp;base64,UklGRg==", ...picture },
      ],
    }),
  ]);
  const drawing = await zipText(bytes, "xl/drawings/drawing1.xml");
  assert.equal(drawing.match(/<xdr:pic>/g).length, 2);
  assert.match(
    await zipText(bytes, "[Content_Types].xml"),
    /Extension="webp" ContentType="image\/webp"/
  );
});

async function formats(rules) {
  const range = [{ row: [0, 3], column: [0, 0] }];
  const bytes = await exportToXlsx([
    sheet({
      luckysheet_conditionformat_save: rules.map((rule) => ({
        type: "default",
        cellrange: range,
        format: { textColor: "#ff0000" },
        ...rule,
      })),
    }),
  ]);
  const xml = await zipText(bytes, SHEET1);
  return {
    bytes,
    rules: xml.match(/<cfRule [^>]*\/>|<cfRule [\s\S]*?<\/cfRule>/g) ?? [],
    imported: (await importXlsx(bytes)).sheets[0]
      .luckysheet_conditionformat_save,
  };
}

test("text rules keep their kind", async () => {
  const names = ["textContains", "textBeginsWith", "textEndsWith"];
  const { rules, imported } = await formats(
    names.map((conditionName) => ({ conditionName, conditionValue: ["ab"] }))
  );
  assert.deepEqual(
    rules.map((rule) => / type="(\w+)"/.exec(rule)[1]),
    ["containsText", "beginsWith", "endsWith"]
  );
  assert.deepEqual(
    imported.map((rule) => rule.conditionName).sort(),
    [...names].sort()
  );
});

test("dates occurring rules carry the formula Excel requires", async () => {
  const periods =
    "yesterday today tomorrow last7Days lastWeek thisWeek nextWeek lastMonth thisMonth nextMonth";
  const { rules, imported } = await formats(
    periods.split(" ").map((period) => ({
      conditionName: "occurrenceDate",
      conditionValue: [period],
    }))
  );
  rules.forEach((rule) => assert.match(rule, /<formula>[^<]*A1[^<]*TODAY\(\)/));
  assert.match(
    rules[1],
    /timePeriod="today"><formula>FLOOR\(A1,1\)=TODAY\(\)</
  );
  assert.deepEqual(
    imported.map((rule) => rule.conditionValue[0]).sort(),
    periods.split(" ").sort()
  );
});

test("format rules with unusable numbers and colours stay valid", async () => {
  const { bytes, rules } = await formats([
    { conditionName: "top10", conditionValue: ["5000"] },
    { conditionName: "top10_percent", conditionValue: ["x"] },
    {
      conditionName: "formula",
      conditionValue: ["=LET(a,A1,a>1)"],
      format: { cellColor: "none" },
    },
    {
      type: "dataBar",
      dataBar: {
        min: { type: "num", value: "x" },
        max: { type: "max" },
        color: "#638ec6",
      },
    },
  ]);
  assert.match(rules[0], /rank="1000"/);
  assert.match(rules[1], /rank="10"/);
  assert.match(rules[2], /_xlfn\.LET\(_xlpm\.a,A1,_xlpm\.a&gt;1\)/);
  assert.match(rules[3], /<cfvo type="num" val="0"\/>/);
  // a solid fill without a colour is painted black
  assert.doesNotMatch(
    /<dxfs[\s\S]*<\/dxfs>/.exec(await zipText(bytes, "xl/styles.xml"))[0],
    /<fill>/
  );
});
