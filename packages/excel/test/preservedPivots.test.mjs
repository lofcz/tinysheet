// PivotTables of a preserved workbook: untouched ones keep their parts byte
// for byte, changed ones get new ones, and slicers follow their report.
import test from "node:test";
import assert from "node:assert/strict";
import JSZip from "jszip";
import * as core from "@lofcz/tinysheet-core";
import { importXlsx, sheetByName } from "./helpers.mjs";
import { exportToXlsx } from "../dist/index.js";

const ROWS = [
  ["Region", "Product", "Sales"],
  ["East", "Pen", 10],
  ["East", "Book", 20],
  ["West", "Pen", 30],
  ["North", "Cup", 5],
];
const grid = (rows, cols) =>
  Array.from({ length: rows }, () => Array.from({ length: cols }, () => null));
const cell = (v) => ({ v, m: String(v), ct: { fa: "General", t: "g" } });

function context(sheets) {
  return {
    ...core.defaultContext({ globalCache: {} }),
    currentSheetId: sheets[0].id,
    lang: "en",
    luckysheetfile: sheets,
    formulaCache: new core.FormulaCache(),
    groupValuesRefreshData: [],
    hooks: {},
  };
}

const PART = /^xl\/(pivotTables|pivotCache|slicerCaches)\/[^/]+\.xml$/;
const NS_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";

/** A workbook with a report and, for each field, a slicer. */
async function source(reports = 1, slicers = []) {
  const data = grid(20, 12);
  ROWS.forEach((row, r) => row.forEach((v, c) => (data[r][c] = cell(v))));
  const ctx = context([
    { name: "Data", id: "data", order: 0, data },
    { name: "Report", id: "report", order: 1, data: grid(40, 30) },
  ]);
  for (let i = 0; i < reports; i += 1) {
    const { pivot } = core.createPivotTable(
      ctx,
      { sheetId: "data", range: { row: [0, 4], column: [0, 2] } },
      { newSheet: false, sheetId: "report", anchor: { r: 2, c: i * 6 } }
    );
    const { error } = core.updatePivotTable(ctx, "report", pivot.id, {
      rows: ["Region"],
      values: [{ field: "Sales", aggregate: "sum" }],
    });
    assert.equal(error, undefined);
  }
  const zip = await JSZip.loadAsync(await exportToXlsx(ctx.luckysheetfile));
  const change = async (path, fn) =>
    zip.file(path, fn(await zip.file(path).async("string")));
  // what TinySheet doesn't model
  await change("xl/pivotTables/pivotTable1.xml", (xml) =>
    xml.replace(" name=", ' chartFormat="7" name=')
  );
  await change("xl/pivotCache/pivotCacheDefinition1.xml", (xml) =>
    xml.replace(
      /<\/pivotCacheDefinition>/,
      '<extLst><ext uri="{725AE2AE-9491-48be-B2B4-4EB974FC3084}" xmlns:x14="' +
        NS_X14 +
        '"><x14:pivotCacheDefinition pivotCacheId="9"/></ext></extLst></pivotCacheDefinition>'
    )
  );
  for (const [i, { field, items, tables }] of slicers.entries()) {
    const path = "xl/slicerCaches/slicerCache" + (i + 1) + ".xml";
    zip.file(
      path,
      '<slicerCacheDefinition xmlns="' +
        NS_X14 +
        '" name="Slicer_' +
        field +
        '" sourceName="' +
        field +
        '"><pivotTables>' +
        tables
          .map((name) => '<pivotTable tabId="2" name="' + name + '"/>')
          .join("") +
        '</pivotTables><data><tabular pivotCacheId="9">' +
        items +
        "</tabular></data></slicerCacheDefinition>"
    );
    await change("[Content_Types].xml", (xml) =>
      xml.replace(
        "</Types>",
        '<Override PartName="/' +
          path +
          '" ContentType="application/vnd.ms-excel.slicerCache+xml"/></Types>'
      )
    );
    await change("xl/_rels/workbook.xml.rels", (xml) =>
      xml.replace(
        "</Relationships>",
        '<Relationship Id="rIdS' +
          i +
          '" Type="http://schemas.microsoft.com/office/2007/relationships/slicerCache" Target="slicerCaches/slicerCache' +
          (i + 1) +
          '.xml"/></Relationships>'
      )
    );
  }
  return zip.generateAsync({ type: "uint8array" });
}

async function open(bytes) {
  const result = await importXlsx(bytes);
  const ctx = context(
    result.sheets.map((sheet) => {
      const data = grid(40, 30);
      sheet.celldata.forEach((c) => (data[c.r][c.c] = c.v));
      return { ...sheet, data };
    })
  );
  const report = ctx.luckysheetfile.find((x) => x.name === "Report");
  return {
    ctx,
    report,
    save: async () =>
      partsOf(
        await exportToXlsx(ctx.luckysheetfile, {
          preservation: result.preservation,
        })
      ),
  };
}

async function partsOf(bytes) {
  const zip = await JSZip.loadAsync(bytes);
  const parts = {};
  for (const path of Object.keys(zip.files)) {
    if (PART.test(path) || path === "xl/workbook.xml") {
      parts[path] = await zip.file(path).async("string");
    }
  }
  const types = await zip.file("[Content_Types].xml").async("string");
  // every part named has its file, every file its name
  const named = [...types.matchAll(/PartName="\/([^"]*)"/g)].map((m) => m[1]);
  assert.deepEqual(
    named.filter((path) => PART.test(path)).sort(),
    Object.keys(parts)
      .filter((path) => PART.test(path))
      .sort()
  );
  return { parts, bytes };
}

const list = (parts, kind) =>
  Object.keys(parts).filter((path) => path.startsWith("xl/" + kind));
const update = (ctx, report, patch, at = 0) =>
  assert.equal(
    core.updatePivotTable(ctx, report.id, report.pivotTables[at].id, patch)
      .error,
    undefined
  );

test("reports nobody changed keep their parts", async () => {
  const bytes = await source(2);
  const before = await partsOf(bytes);
  const { ctx, report, save } = await open(bytes);
  assert.equal(report.pivotTables.length, 2);
  report.data[30][0] = cell("note");
  let { parts } = await save();
  [...list(parts, "pivot"), ...list(before.parts, "pivot")].forEach((path) =>
    assert.equal(parts[path], before.parts[path], path)
  );
  // a change to one leaves the other alone
  update(ctx, report, { rows: ["Product"] }, 1);
  ({ parts } = await save());
  const first = "xl/pivotTables/pivotTable1.xml";
  assert.equal(parts[first], before.parts[first]);
});

test("changed, new and removed reports", async () => {
  const { ctx, report, save } = await open(await source(2));
  update(ctx, report, {
    name: "Products",
    rows: ["Product"],
    values: [{ field: "Sales", aggregate: "sum", numberFormat: "0.000" }],
  });
  let { parts, bytes } = await save();
  assert.equal(list(parts, "pivotTables").length, 2);
  assert.equal(list(parts, "pivotCache").length, 4);
  let back = sheetByName(await importXlsx(bytes), "Report").pivotTables;
  const changed = back.find((p) => p.name === "Products");
  assert.deepEqual(changed.rows, ["Product"]);
  assert.equal(changed.values[0].numberFormat, "0.000");
  assert.equal(back.length, 2);

  core.deletePivotTable(ctx, report.id, report.pivotTables[1].id);
  const { pivot } = core.createPivotTable(
    ctx,
    {
      sheetId: ctx.luckysheetfile.find((x) => x.name === "Data").id,
      range: { row: [0, 4], column: [0, 2] },
    },
    { newSheet: false, sheetId: report.id, anchor: { r: 20, c: 0 } }
  );
  core.updatePivotTable(ctx, report.id, pivot.id, { name: "Third" });
  ({ parts, bytes } = await save());
  back = sheetByName(await importXlsx(bytes), "Report").pivotTables;
  assert.deepEqual(back.map((p) => p.name).sort(), ["Products", "Third"]);
  assert.equal(list(parts, "pivotCache").length, 4);
  assert.equal(parts["xl/workbook.xml"].match(/<pivotCache /g).length, 2);

  while (report.pivotTables?.length) {
    core.deletePivotTable(ctx, report.id, report.pivotTables[0].id);
  }
  ({ parts } = await save());
  assert.deepEqual(list(parts, "pivot"), []);
  assert.doesNotMatch(parts["xl/workbook.xml"], /pivotCache/);
});

test("slicers follow the report they filter", async () => {
  const { ctx, report, save } = await open(
    await source(1, [
      {
        field: "Region",
        items:
          '<items count="3"><i x="2" s="1"/><i x="0" s="1"/><i x="1"/></items>',
        tables: ["PivotTable1"],
      },
      {
        field: "Sales",
        items: '<items count="1"><i x="0" s="1"/></items>',
        tables: ["PivotTable1"],
      },
    ])
  );
  update(ctx, report, {
    name: "Mine",
    fields: {
      Region: {
        ...report.pivotTables[0].fields?.Region,
        hiddenItems: ["s:east"],
      },
    },
  });
  const { parts } = await save();
  const region = parts["xl/slicerCaches/slicerCache1.xml"];
  const sales = parts["xl/slicerCaches/slicerCache2.xml"];
  assert.match(region, /<pivotTable tabId="2" name="Mine"\/>/);
  assert.match(
    region,
    /<items count="3"><i x="2" s="1"\/><i x="0"\/><i x="1" s="1"\/><\/items>/
  );
  const [cache] = list(parts, "pivotCache/pivotCacheDefinition");
  const id = /<x14:pivotCacheDefinition pivotCacheId="(\d+)"/.exec(
    parts[cache]
  )[1];
  [region, sales].forEach((xml) =>
    assert.ok(xml.includes(' pivotCacheId="' + id + '"'))
  );
  // a slicer needs the items of its field, in the cache and in the report
  assert.match(
    parts[cache],
    /<cacheField name="Sales"[^>]*><sharedItems [^>]*count="4"><n v="10"\/>/
  );
  assert.match(sales, /<items count="4">/);
  const table = parts[list(parts, "pivotTables")[0]];
  assert.match(
    table,
    /<pivotField dataField="1"[^>]*><items count="5"><item x="0"\/>/
  );
});

test("a slicer of several reports lets go of the changed one", async () => {
  const tables = ["PivotTable1", "PivotTable2"];
  const { ctx, report, save } = await open(
    await source(2, [
      {
        field: "Region",
        items: '<items count="1"><i x="0" s="1"/></items>',
        tables,
      },
    ])
  );
  update(ctx, report, { rows: ["Product"] }, 1);
  const { parts } = await save();
  assert.match(
    parts["xl/slicerCaches/slicerCache1.xml"],
    /<pivotTables><pivotTable tabId="2" name="PivotTable1"\/><\/pivotTables>/
  );
});

test("a slicer filters by a field that isn't in the report", async () => {
  const items =
    '<items count="3"><i x="0" s="1"/><i x="1" s="1"/><i x="2"/></items>';
  const hide = async (bytes) => {
    const zip = await JSZip.loadAsync(bytes);
    const path = "xl/pivotTables/pivotTable1.xml";
    let at = -1;
    const xml = (await zip.file(path).async("string")).replace(
      /<pivotField\b[^>]*\/>/,
      (tag) => {
        at += 1;
        return (
          tag.slice(0, -2) +
          '><items count="4"><item x="0"/><item x="1"/><item h="1" x="2"/><item t="default"/></items></pivotField>'
        );
      }
    );
    assert.equal(at, 0);
    zip.file(path, xml);
    return zip.generateAsync({ type: "uint8array" });
  };
  const total = async (slicers) => {
    const { ctx, report } = await open(await hide(await source(1, slicers)));
    assert.equal(
      core.refreshPivotTable(ctx, report.id, report.pivotTables[0].id).error,
      undefined
    );
    // Excel would refresh it without the slicer, which only a preserved
    // workbook has
    const plain = await partsOf(await exportToXlsx(ctx.luckysheetfile));
    assert.equal(
      / refreshOnLoad="1"/.test(
        plain.parts["xl/pivotCache/pivotCacheDefinition1.xml"]
      ),
      slicers.length === 0
    );
    return report.data.flat().findLast((c) => typeof c?.v === "number").v;
  };
  // Pen, the third product, sold 40 of 65
  assert.equal(
    await total([{ field: "Product", items, tables: ["PivotTable1"] }]),
    25
  );
  // Excel ignores what is left of a filter otherwise
  assert.equal(await total([]), 65);
});

test("sheets of reports and of their source are renamed, copied, deleted", async () => {
  const bytes = await source(1, [
    {
      field: "Region",
      items: '<items count="1"><i x="0" s="1"/></items>',
      tables: ["PivotTable1"],
    },
  ]);
  const renamed = await open(bytes);
  renamed.ctx.luckysheetfile.find((x) => x.name === "Data").name = "A & B";
  const { parts } = await renamed.save();
  assert.match(
    parts["xl/pivotCache/pivotCacheDefinition1.xml"],
    /<worksheetSource ref="A1:C5" sheet="A &amp; B"\/>/
  );
  assert.match(parts["xl/pivotTables/pivotTable1.xml"], / chartFormat="7"/);

  const copied = await open(bytes);
  const copy = structuredClone(copied.report);
  Object.assign(copy, { id: "copy", name: "Copy" });
  Object.assign(copy.pivotTables[0], { id: "p9", name: "PivotTable9" });
  copied.ctx.luckysheetfile.push(copy);
  const two = (await copied.save()).parts;
  assert.equal(list(two, "pivotTables").length, 2);
  assert.equal(list(two, "pivotCache").length, 4);

  const deleted = await open(bytes);
  deleted.ctx.luckysheetfile.splice(
    deleted.ctx.luckysheetfile.indexOf(deleted.report),
    1
  );
  const none = (await deleted.save()).parts;
  assert.deepEqual(list(none, "pivotTables"), []);
  Object.entries(none)
    .filter(([path]) => path.startsWith("xl/slicerCaches"))
    .forEach(([, xml]) => assert.doesNotMatch(xml, /<pivotTable /));
});
