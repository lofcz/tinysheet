// How the importer reads package parts: any well-formed spelling of the same
// XML gives the same workbook, and malformed or excessive parts cost no more
// than their size.
import test from "node:test";
import assert from "node:assert/strict";
import JSZip from "jszip";
import {
  exportToXlsx,
  parsePivotTableXml,
  partRelationships,
  readPivotTables,
} from "../dist/index.js";
import { importXlsx, patchZip, zipText } from "./helpers.mjs";
import { tinySheetWorkbook } from "./fixtures/tinysheetWorkbook.mjs";

const LIMIT_MS = 5000;
const REPEAT = 60000;
const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_REL =
  "http://schemas.openxmlformats.org/package/2006/relationships";

const relationships = (rels) =>
  `<Relationships xmlns="${PACKAGE_REL}">${rels
    .map(
      ([id, type, target]) =>
        `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`
    )
    .join("")}</Relationships>`;

/** A workbook with one sheet; `rels` are those of the sheet, `parts` extra parts. */
async function importBook({ sheet = "", rels = [], parts = {} } = {}) {
  const zip = new JSZip();
  const all = {
    "[Content_Types].xml":
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>',
    "_rels/.rels": relationships([
      ["rId1", `${REL}/officeDocument`, "xl/workbook.xml"],
    ]),
    "xl/workbook.xml": `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": relationships([
      ["rId1", `${REL}/worksheet`, "worksheets/sheet1.xml"],
      ["rId2", `${REL}/styles`, "styles.xml"],
      ["rId3", `${REL}/theme`, "theme/theme1.xml"],
      [
        "rId4",
        "http://schemas.microsoft.com/office/2017/10/relationships/person",
        "persons/person.xml",
      ],
    ]),
    "xl/worksheets/sheet1.xml": `<worksheet xmlns="${MAIN}" xmlns:r="${REL}"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>${sheet}</worksheet>`,
    "xl/worksheets/_rels/sheet1.xml.rels": relationships(rels),
    ...parts,
  };
  for (const [path, text] of Object.entries(all)) {
    if (text !== undefined) zip.file(path, text);
  }
  const bytes = await zip.generateAsync({
    type: "nodebuffer",
    compression: "DEFLATE",
  });
  return importXlsx(bytes);
}

async function importsQuickly(book) {
  const start = performance.now();
  const result = await importBook(book);
  const elapsed = performance.now() - start;
  assert.equal(result.sheets[0].celldata[0].v.v, 1);
  assert.ok(elapsed < LIMIT_MS, `took ${Math.round(elapsed)} ms`);
  return result.sheets[0];
}

/** One sheet relationship to `path` (below xl/) with `text`. */
const withPart = (type, path, text, more = {}) => ({
  rels: [["rId1", type, `../${path}`]],
  parts: { [`xl/${path}`]: text, ...more },
});

const table = (inner) =>
  withPart(
    `${REL}/table`,
    "tables/table1.xml",
    `<table xmlns="${MAIN}" id="1" name="T" displayName="T" ref="A1:A4">${inner}</table>`
  );
const THREADED =
  "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment";
const PIVOT_RELS = {
  "xl/pivotTables/_rels/pivotTable1.xml.rels": relationships([
    [
      "rId1",
      `${REL}/pivotCacheDefinition`,
      "../pivotCache/pivotCacheDefinition1.xml",
    ],
  ]),
};
const pivot = (definition, cache) =>
  withPart(
    `${REL}/pivotTable`,
    "pivotTables/pivotTable1.xml",
    `<pivotTableDefinition name="P"><location ref="C3:D5"/>${definition}</pivotTableDefinition>`,
    {
      ...PIVOT_RELS,
      "xl/pivotCache/pivotCacheDefinition1.xml": `<pivotCacheDefinition>${cache}</pivotCacheDefinition>`,
    }
  );

for (const [label, book] of [
  [
    "relationships",
    {
      parts: {
        "xl/worksheets/_rels/sheet1.xml.rels": "<Relationship ".repeat(REPEAT),
      },
    },
  ],
  [
    "fonts",
    {
      parts: {
        "xl/styles.xml": `<styleSheet><fonts>${"<font a ".repeat(REPEAT)}</fonts></styleSheet>`,
      },
    },
  ],
  ["table columns", table("<tableColumn>".repeat(REPEAT * 2))],
  [
    "filter columns",
    table(`<autoFilter>${"<filterColumn>".repeat(REPEAT * 2)}</autoFilter>`),
  ],
  [
    "threaded comments",
    withPart(
      THREADED,
      "threadedComments/threadedComment1.xml",
      "<threadedComment>".repeat(REPEAT * 2)
    ),
  ],
  [
    "persons",
    withPart(
      THREADED,
      "threadedComments/threadedComment1.xml",
      '<threadedComment ref="A1" id="{1}"/>',
      { "xl/persons/person.xml": "<person ".repeat(REPEAT * 2) }
    ),
  ],
  [
    "note shapes",
    withPart(
      `${REL}/vmlDrawing`,
      "drawings/vmlDrawing1.vml",
      "<v:shape>".repeat(REPEAT * 3)
    ),
  ],
  ["pivot fields", pivot("<pivotField>".repeat(REPEAT * 2), "")],
  ["pivot cache fields", pivot("", "<cacheField>".repeat(REPEAT * 2))],
]) {
  test(`unclosed ${label} import without delay`, () => importsQuickly(book));
}

test("a long attribute name imports without delay", () =>
  importsQuickly({
    parts: {
      "xl/styles.xml": `<styleSheet><fonts><font ${"b".repeat(REPEAT * 5)}/></fonts></styleSheet>`,
    },
  }));

test("many notes import without delay", async () => {
  const count = 100000;
  const notes = Array.from(
    { length: count },
    (_, i) => `<comment ref="B${i + 1}"><text><t>n${i}</t></text></comment>`
  ).join("");
  const sheet = await importsQuickly(
    withPart(
      `${REL}/comments`,
      "comments1.xml",
      `<comments xmlns="${MAIN}"><commentList>${notes}</commentList></comments>`
    )
  );
  const last = sheet.celldata.find(({ r, c }) => r === count - 1 && c === 1);
  assert.equal(last.v.ps.value, `n${count - 1}`);
});

test("repeated filters of one column import without delay", async () => {
  const sheet = await importsQuickly(
    withPart(
      `${REL}/table`,
      "tables/table1.xml",
      `<table id="1" name="T" displayName="T" ref="A1:A1000000"><autoFilter>${'<filterColumn colId="0"><top10 val="3"/></filterColumn>'.repeat(3000)}</autoFilter><tableColumns><tableColumn id="1" name="a"/></tableColumns></table>`
    )
  );
  assert.deepEqual(Object.keys(sheet.tables[0].filters), ["0"]);
});

test("nested LET calls in a name export without delay", async () => {
  const start = performance.now();
  await exportToXlsx([
    {
      name: "S",
      celldata: [],
      definedNames: [
        {
          name: "N",
          refersTo: `=${"LET(x,1,".repeat(REPEAT)}x${")".repeat(REPEAT)}`,
        },
      ],
    },
  ]);
  assert.ok(performance.now() - start < LIMIT_MS);
});

test("deeply nested drawing and theme parts do not stop the import", async () => {
  const deep = "<a:x>".repeat(REPEAT) + "</a:x>".repeat(REPEAT);
  await importsQuickly({
    sheet: '<drawing r:id="rId1"/>',
    ...withPart(
      `${REL}/drawing`,
      "drawings/drawing1.xml",
      `<xdr:wsDr>${deep}</xdr:wsDr>`,
      { "xl/theme/theme1.xml": `<a:theme>${deep}</a:theme>` }
    ),
  });
});

test("a table or a note beyond the last cell is left out", async () => {
  const beyond = await importsQuickly(
    withPart(
      `${REL}/table`,
      "tables/table1.xml",
      '<table id="1" name="T" displayName="T" ref="A1:A9999999999"><tableColumns><tableColumn id="1" name="a"/></tableColumns></table>'
    )
  );
  assert.equal(beyond.tables, undefined);
  const note = await importsQuickly(
    withPart(
      `${REL}/comments`,
      "comments1.xml",
      '<comments><commentList><comment ref="A9999999999"><text><t>x</t></text></comment></commentList></comments>'
    )
  );
  assert.ok(note.row <= 1048576);
});

test("impossible character references stay as text", async () => {
  const sheet = await importsQuickly(
    withPart(
      THREADED,
      "threadedComments/threadedComment1.xml",
      '<threadedComment ref="A1" id="{1}"><text>&#x110000; &#99999999; &constructor; &#x1F600;&#128512;</text></threadedComment>',
      { "xl/theme/theme1.xml": '<a:theme name="&#x110000;"/>' }
    )
  );
  assert.equal(
    sheet.threadedComments[0].text,
    "&#x110000; &#99999999; &constructor; 😀😀"
  );
});

// ---------------------------------------------------------------------------
// One workbook in several spellings
// ---------------------------------------------------------------------------

const TAG = /<[A-Za-z/][^<>]*>/g;
const FEATURES = {
  ...tinySheetWorkbook()[0],
  tables: [
    {
      name: "Items",
      range: { row: [20, 22], column: [0, 1] },
      headerRow: true,
      columns: [{ name: "a > b" }, { name: "c" }],
      filters: {
        0: {
          condition: { type: "custom", op1: "beginsWith", value1: "x" },
          rowhidden: {},
        },
      },
    },
  ],
  sparklineGroups: [
    { type: "column", sparklines: [{ r: 0, c: 9, f: "Report!A1:A3" }] },
  ],
  threadedComments: [
    {
      id: "5F1B9B0E-7E1F-4B1B-9C55-0B1D0E3A7C11",
      r: 7,
      c: 7,
      author: { id: "u1", name: "A & B" },
      created: "2024-01-02T03:04:05.000Z",
      text: "thread <1>",
      replies: [],
    },
  ],
  pageSetup: { orientation: "landscape", header: { center: "a & b" } },
};
const book = await exportToXlsx([FEATURES, ...tinySheetWorkbook().slice(1)]);
const comparable = async (bytes) => {
  const { sheets } = await importXlsx(bytes);
  return JSON.parse(
    JSON.stringify(
      sheets.map((sheet) => ({ celldata: sheet.celldata, ...sheet })),
      (key, value) =>
        typeof value === "string" && value.startsWith("spk_") ? "id" : value
    )
  );
};
const plain = await comparable(book);

async function respelled(change) {
  const zip = await JSZip.loadAsync(book);
  const patches = {};
  for (const path of Object.keys(zip.files)) {
    if (/\.(xml|rels)$/.test(path)) {
      patches[path] = (text) =>
        change(text.replace(/^<\?xml[^>]*\?>\s*/, ""), path);
    }
  }
  return comparable(await patchZip(book, patches));
}

test("the spelled workbook has the features the readers cover", () => {
  assert.ok(plain[0].sparklineGroups.length);
  assert.ok(plain[0].threadedComments.length);
  assert.ok(plain[0].pageSetup.header.center);
  assert.ok(plain.some((sheet) => sheet.tables?.length));
});

test("attributes in single quotes", async () => {
  const read = await respelled((xml) =>
    xml.replace(TAG, (tag) => tag.replace(/([\w:]+)="([^"']*)"/g, "$1='$2'"))
  );
  assert.deepEqual(read, plain);
});

test('a raw ">" inside attribute values', async () => {
  const read = await respelled((xml) =>
    xml.replace(TAG, (tag) =>
      tag.replace(/"[^"]*"/g, (value) => value.replace(/&gt;/g, ">"))
    )
  );
  assert.deepEqual(read, plain);
});

test("comments, instructions and commented-out elements", async () => {
  const read = await respelled((xml) =>
    xml
      .replace(/^<[^>]*>/, (root) => `<!-- <a b="--> ${root}<!--x--><?y <z>?>`)
      .replace(
        /<pageSetup\b/,
        '<!--<pageSetup orientation="portrait"/>--><pageSetup'
      )
  );
  assert.deepEqual(read, plain);
});

test("the prefixes Python's ElementTree writes", async () => {
  const read = await respelled((xml, path) => {
    if (path === "[Content_Types].xml") return xml;
    const root = /<[^>]*>/.exec(xml)[0];
    const uris = [...root.matchAll(/xmlns(?::(\w+))?="([^"]*)"/g)];
    // parts with declarations further down keep their prefixes
    if ((xml.match(/xmlns/g) ?? []).length !== uris.length) return xml;
    const names = new Map(
      uris.map(([, prefix], i) => [prefix ?? "", `ns${i}`])
    );
    return xml.replace(TAG, (tag) =>
      tag.replace(
        /"[^"]*"|xmlns(?::(\w+))?(?==)|(<\/?|\s)(?:(\w+):)?([\w.-]+)(?=[\s=/>])/g,
        (whole, declared, before, prefix, name) => {
          if (whole[0] === '"') return whole;
          if (!before) return `xmlns:${names.get(declared ?? "")}`;
          if (name === "xmlns") return `${before}xmlns:${names.get("")}`;
          if (!prefix && before[0] !== "<") return whole;
          if (prefix === "xmlns") return `${before}xmlns:${names.get(name)}`;
          const renamed = names.get(prefix ?? "");
          return renamed ? `${before}${renamed}:${name}` : whole;
        }
      )
    );
  });
  assert.deepEqual(read, plain);
});

test("text in CDATA sections", async () => {
  const text = 'a <b> & "c" <!-- d --> <?e?>';
  const sheet = await importsQuickly(
    withPart(
      THREADED,
      "threadedComments/threadedComment1.xml",
      `<threadedComment ref="A1" id="{1}"><text><![CDATA[${text}]]></text></threadedComment>`
    )
  );
  assert.equal(sheet.threadedComments[0].text, text);
});

// ---------------------------------------------------------------------------
// Relationship targets
// ---------------------------------------------------------------------------

test("targets with other letter case, percent-encoding, dots and an absolute path", async () => {
  const note = (text) =>
    `<comments><commentList><comment ref="A1"><text><t>${text}</t></text></comment></commentList></comments>`;
  for (const [target, path] of [
    ["../notes%20of%20A&amp;B.xml", "xl/notes of A&B.xml"],
    ["../Comments1.XML", "xl/comments1.xml"],
    ["/xl/./x/../comments1.xml", "xl/comments1.xml"],
    ["../caf%C3%A9.xml", "xl/café.xml"],
  ]) {
    const { sheets } = await importBook({
      rels: [["rId1", `${REL}/comments`, target]],
      parts: { [path]: note("found") },
    });
    assert.equal(sheets[0].data[0][0].ps?.value, "found", target);
  }
});

const NOTE =
  '<comments><commentList><comment ref="A1"><text><t>found</t></text></comment></commentList></comments>';

test("a relationships part with other letter case is found", async () => {
  const { sheets } = await importBook({
    parts: {
      "xl/worksheets/_rels/sheet1.xml.rels": undefined,
      "xl/worksheets/_rels/Sheet1.XML.rels": relationships([
        ["rId1", `${REL}/comments`, "../comments1.xml"],
      ]),
      "xl/comments1.xml": NOTE,
    },
  });
  assert.equal(sheets[0].data[0][0].ps?.value, "found");
});

for (const folder of ["", "book/"]) {
  test(`the workbook part in folder "${folder}"`, async () => {
    const { sheets } = await importBook({
      parts: {
        "_rels/.rels": relationships([
          ["rId1", `${REL}/officeDocument`, `${folder}wb.xml`],
        ]),
        "[Content_Types].xml": `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/${folder}wb.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>`,
        "xl/workbook.xml": undefined,
        "xl/_rels/workbook.xml.rels": undefined,
        [`${folder}wb.xml`]: `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
        [`${folder}_rels/wb.xml.rels`]: relationships([
          ["rId1", `${REL}/worksheet`, "s/1.xml"],
        ]),
        [`${folder}s/1.xml`]: `<worksheet xmlns="${MAIN}"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>`,
        [`${folder}s/_rels/1.xml.rels`]: relationships([
          ["rId1", `${REL}/comments`, "../c.xml"],
        ]),
        [`${folder}c.xml`]: NOTE,
      },
    });
    assert.equal(sheets[0].data[0][0].v, 1);
    assert.equal(sheets[0].data[0][0].ps?.value, "found");
  });
}

test("the drawings of a sheet and of a chart are found by an escaped target", async () => {
  const shape = (prefix, name) =>
    `<${prefix}:sp><${prefix}:nvSpPr><${prefix}:cNvPr id="2" name="${name}"/><${prefix}:cNvSpPr/></${prefix}:nvSpPr><${prefix}:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="95250" cy="95250"/></a:xfrm><a:prstGeom prst="rect"/></${prefix}:spPr></${prefix}:sp>`;
  const anchor = (content) =>
    `<xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>${content}<xdr:clientData/></xdr:twoCellAnchor>`;
  const book = (target, name) => ({
    sheet: '<drawing r:id="rId1"/>',
    rels: [["rId1", `${REL}/drawing`, `../drawings/${target}`]],
    parts: {
      [`xl/drawings/${name}`]: `<xdr:wsDr xmlns:r="${REL}">${anchor(shape("xdr", "Box"))}${anchor('<xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame>')}</xdr:wsDr>`,
      [`xl/drawings/_rels/${name}.rels`]: relationships([
        ["rId1", `${REL}/chart`, "../charts/chart1.xml"],
      ]),
      "xl/charts/chart1.xml": `<c:chartSpace xmlns:r="${REL}"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>S!$A$1</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart><c:userShapes r:id="rId1"/></c:chartSpace>`,
      "xl/charts/_rels/chart1.xml.rels": relationships([
        ["rId1", `${REL}/chartUserShapes`, "../drawings/c&amp;d.xml"],
      ]),
      "xl/drawings/c&d.xml": `<c:userShapes><cdr:relSizeAnchor><cdr:from><cdr:x>0.1</cdr:x><cdr:y>0.1</cdr:y></cdr:from><cdr:to><cdr:x>0.5</cdr:x><cdr:y>0.5</cdr:y></cdr:to>${shape("cdr", "Note")}</cdr:relSizeAnchor></c:userShapes>`,
    },
  });
  const escaped = await importBook(book("a&amp;b.xml", "a&b.xml"));
  assert.equal(escaped.sheets[0].shapes?.length, 1);
  const { sheets } = await importBook(book("a.xml", "a.xml"));
  assert.equal(sheets[0].charts?.length, 1);
  assert.equal(sheets[0].charts[0].shapes?.length, 1);
});

for (const [target, path] of [
  ["../drawings/a&amp;b.xml", "xl/drawings/a&b.xml"],
  ["../pictures/d.xml", "xl/pictures/d.xml"],
]) {
  test(`the chart and the picture of the drawing ${path} are read`, async () => {
    const anchor = (content) =>
      `<xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>${content}<xdr:clientData/></xdr:twoCellAnchor>`;
    const relsPath = path.replace(/([^/]+)$/, "_rels/$1.rels");
    const { sheets } = await importBook({
      sheet: '<drawing r:id="rId1"/>',
      rels: [["rId1", `${REL}/drawing`, target]],
      parts: {
        [path]: `<xdr:wsDr xmlns:r="${REL}">${anchor('<xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame>')}${anchor('<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="3" name="P"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"/></xdr:spPr></xdr:pic>')}</xdr:wsDr>`,
        [relsPath]: relationships([
          ["rId1", `${REL}/chart`, "../charts/chart1.xml"],
          ["rId2", `${REL}/image`, "../media/image1.png"],
        ]),
        "xl/charts/chart1.xml":
          '<c:chartSpace><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>S!$A$1</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>',
        "xl/media/image1.png": "png",
      },
    });
    assert.equal(sheets[0].charts?.length, 1);
    assert.equal(sheets[0].images?.length, 1);
  });
}

test("partRelationships decodes targets once and keeps external ones", () => {
  const rels = partRelationships(
    {
      "xl/_rels/a.xml.rels":
        "<p:Relationships><p:Relationship Id='1' Type='t' Target='b&amp;amp;c.xml'/><p:Relationship Id='2' Type='t' TargetMode='External' Target='http://x/?a=1&amp;b=2'></p:Relationship></p:Relationships>",
    },
    "xl/a.xml"
  );
  assert.deepEqual(rels, [
    { id: "1", type: "t", target: "xl/b&amp;c.xml" },
    { id: "2", type: "t", target: "http://x/?a=1&b=2" },
  ]);
});

// ---------------------------------------------------------------------------
// Values
// ---------------------------------------------------------------------------

test("_xHHHH_ escapes in names, notes and headers", async () => {
  const { sheets } = await importBook({
    sheet:
      "<headerFooter><oddHeader>&amp;Ca_x0009_b _x005F_x0041_</oddHeader></headerFooter>",
    rels: [
      ["rId1", `${REL}/table`, "../tables/table1.xml"],
      ["rId2", `${REL}/comments`, "../comments1.xml"],
    ],
    parts: {
      "xl/tables/table1.xml":
        '<table id="1" name="T" displayName="T" ref="A1:A2"><tableColumns><tableColumn id="1" name="Net_x000a_price"/></tableColumns></table>',
      "xl/comments1.xml":
        "<comments><commentList><comment ref='B1'><text><t>a_x000D_\nb_x0009_c</t></text></comment></commentList></comments>",
    },
  });
  const [sheet] = sheets;
  assert.equal(sheet.tables[0].columns[0].name, "Net\nprice");
  assert.equal(sheet.data[0][1].ps.value, "a\nb\tc");
  assert.equal(sheet.pageSetup.header.center, "a\tb _x0041_");
});

test("filters: date groups, escaped wildcards and spelled-out booleans", async () => {
  const filter = (inner) =>
    table(
      `<autoFilter ref="A1:A4"><filterColumn colId="0">${inner}</filterColumn></autoFilter><tableColumns><tableColumn id="1" name="a"/></tableColumns>`
    );
  const cells = [45292, 45323, 45658]
    .map((v, i) => `<row r="${i + 2}"><c r="A${i + 2}"><v>${v}</v></c></row>`)
    .join("");
  const read = async (inner) => {
    const part = filter(inner);
    part.parts["xl/worksheets/sheet1.xml"] =
      `<worksheet xmlns="${MAIN}"><sheetData><row r="1"><c r="A1"><v>1</v></c></row>${cells}</sheetData></worksheet>`;
    return (await importBook(part)).sheets[0].tables[0].filters[0];
  };
  // 2024-01-01, 2024-02-01 and 2025-01-01: February 2024 and all of 2025
  const dates = await read(
    '<filters><dateGroupItem year="2024" month="2" dateTimeGrouping="month"/><dateGroupItem year="2025" dateTimeGrouping="year"/></filters>'
  );
  assert.deepEqual(dates.rowhidden, { 1: 0 });
  const literal = await read(
    '<customFilters and="true"><customFilter val="a~*"/><customFilter operator="notEqual" val="b*"/></customFilters>'
  );
  assert.deepEqual(literal.condition, {
    type: "custom",
    op1: "equals",
    value1: "a~*",
    join: "and",
    op2: "notBeginsWith",
    value2: "b",
  });
  const top = await read('<top10 top="false" percent="true" val="3"/>');
  assert.deepEqual(top.condition, {
    type: "top10",
    count: 3,
    bottom: true,
    percent: true,
  });
});

test("the items of a grouped pivot field are its groups", () => {
  const read = parsePivotTableXml(
    '<pivotTableDefinition name="P" outline="false"><location ref="A3:B6"/><pivotFields><pivotField axis="axisRow"><items><item x="0"/><item x="1" h="1"/></items></pivotField><pivotField axis="axisCol"><items><item x="1" h="true"/><item x="2"/></items></pivotField></pivotFields><rowFields><field x="0"/></rowFields><colFields><field x="1"/></colFields></pivotTableDefinition>',
    '<pivotCacheDefinition><cacheSource><worksheetSource ref="A1:B9" sheet="S"/></cacheSource><cacheFields><cacheField name="When"><sharedItems><d v="2024-01-05T00:00:00"/><d v="2024-02-05T00:00:00"/></sharedItems><fieldGroup base="0"><rangePr groupBy="months"/><groupItems><s v="Jan"/><s v="Feb"/></groupItems></fieldGroup></cacheField><cacheField name="Years" databaseField="0"><fieldGroup base="0"><rangePr groupBy="years"/><groupItems><s v="&lt;1/5/2024"/><s v="2024"/><s v="2025"/></groupItems></fieldGroup></cacheField></cacheFields></pivotCacheDefinition>',
    () => "1",
    "p"
  );
  assert.deepEqual(read.fields.When.hiddenItems, ["m:2"]);
  assert.deepEqual(read.fields["When|years"].hiddenItems, ["y:2024"]);
  assert.equal(read.options.layout, "tabular");
});

test("PivotTables of a Strict package are read", () => {
  const strict = "http://purl.oclc.org/ooxml/officeDocument/relationships";
  const sheets = [{ name: "S", id: "7" }];
  readPivotTables({
    sheets,
    files: {
      "xl/workbook.xml":
        '<workbook><sheets><sheet name="S" r:id="r1"/></sheets></workbook>',
      "xl/_rels/workbook.xml.rels": relationships([
        ["r1", `${strict}/worksheet`, "s.xml"],
      ]),
      "xl/_rels/s.xml.rels": relationships([
        ["r1", `${strict}/pivotTable`, "p.xml"],
      ]),
      "xl/_rels/p.xml.rels": relationships([
        ["r1", `${strict}/pivotCacheDefinition`, "c.xml"],
      ]),
      "xl/p.xml":
        '<pivotTableDefinition name="P"><location ref="C3:D5"/></pivotTableDefinition>',
      "xl/c.xml":
        '<pivotCacheDefinition><worksheetSource ref="A1:B2" sheet="S"/></pivotCacheDefinition>',
    },
  });
  assert.equal(sheets[0].pivotTables[0].source.sheetId, "7");
});

test("defined names: decoded once, text of every spelling", async () => {
  const names = `<definedNames><definedName name='Txt' comment='&amp;lt;'>&quot;&#x41;&#128512;&amp;lt;&quot;</definedName><definedName name="Cd"><![CDATA[1<2]]></definedName></definedNames>`;
  const { sheets } = await importBook({
    parts: {
      "xl/workbook.xml": `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets>${names}<calcPr calcMode='manual' iterate='true'/></workbook>`,
    },
  });
  assert.deepEqual(sheets[0].definedNames, [
    { name: "Txt", refersTo: '="A😀&lt;"', comment: "&lt;" },
    { name: "Cd", refersTo: "=1<2" },
  ]);
  assert.deepEqual(sheets[0].calcSettings, { mode: "manual", iterate: true });
});
