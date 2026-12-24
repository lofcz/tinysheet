// Every setting of a PivotTable through xlsx and back: the model, the parts
// (order of the elements and required attributes by ECMA-376 Part 1, 18.10)
// and the report TinySheet makes of the imported model.
import test from "node:test";
import assert from "node:assert/strict";
import * as core from "@lofcz/tinysheet-core";
import { importXlsx, sheetByName, zipText } from "./helpers.mjs";
import { exportToXlsx } from "../dist/index.js";

const day = (y, m, d) => Date.UTC(y, m - 1, d) / 86400000 + 25569;
const at = (serial, h, min = 0, s = 0) =>
  serial + (h * 3600 + min * 60 + s) / 86400;

const DATA = [
  ["Region", "Product", "Date", "Age", "Sales", "Cost", "Closed"],
  ["East", "Pen", day(2023, 1, 5), 21, 10, 4, true],
  ["East", "Book", day(2023, 5, 17), 34, 20, 9, false],
  ["West", "Pen", day(2024, 5, 18), 45, 30, 11, true],
  ["West", "Book", day(2024, 11, 2), 38, 40, 25, true],
  ["North", "Cup", day(2025, 2, 28), 63, 5, 1, false],
  ["South", "Pen", day(2025, 3, 1), 29, 15, 8, true],
  ["South", "Cup", day(2023, 1, 6), 57, 25, 12, false],
];

const grid = (rows, cols) =>
  Array.from({ length: rows }, () => Array.from({ length: cols }, () => null));

function cellOf(v, format) {
  if (v == null) return null;
  if (typeof v === "boolean")
    return { v, m: v ? "TRUE" : "FALSE", ct: { fa: "General", t: "b" } };
  if (typeof v !== "number") return { v, m: v, ct: { fa: "General", t: "g" } };
  const fa = format ?? "General";
  return {
    v,
    m: String(core.update(fa, v)),
    ct: { fa, t: format ? "d" : "n" },
  };
}

function workbook(rows = DATA, dates = { 2: "yyyy-mm-dd" }) {
  const data = grid(rows.length + 3, rows[0].length + 2);
  rows.forEach((row, r) =>
    row.forEach((v, c) => {
      data[r][c] = cellOf(v, r ? dates[c] : undefined);
    })
  );
  return {
    ...core.defaultContext({ globalCache: {} }),
    currentSheetId: "data",
    lang: "en",
    luckysheetfile: [
      { name: "Data", id: "data", order: 0, data },
      { name: "Report", id: "report", order: 1, data: grid(80, 30) },
    ],
    formulaCache: new core.FormulaCache(),
    groupValuesRefreshData: [],
    hooks: {},
  };
}

function makePivot(ctx, patch, rows = DATA) {
  const { pivot, error } = core.createPivotTable(
    ctx,
    {
      sheetId: "data",
      range: { row: [0, rows.length - 1], column: [0, rows[0].length - 1] },
    },
    { newSheet: false, sheetId: "report", anchor: { r: 5, c: 0 } }
  );
  assert.equal(error, undefined);
  assert.equal(
    core.updatePivotTable(ctx, "report", pivot.id, patch).error,
    undefined
  );
  return ctx.luckysheetfile[1].pivotTables[0];
}

const shown = (sheet) =>
  sheet.data.map((row) =>
    row
      .map((c) => (c?.v == null ? "" : `${c.m ?? c.v}`))
      .join("|")
      .replace(/\|+$/, "")
  );

/** The imported workbook as the editor has it. */
function opened(result) {
  return {
    ...workbook(),
    currentSheetId: result.sheets[0].id,
    luckysheetfile: result.sheets.map((sheet) => {
      const data = grid(80, 30);
      sheet.celldata.forEach((c) => {
        if (data[c.r]) data[c.r][c.c] = c.v;
      });
      return { ...sheet, data };
    }),
  };
}

const ORDER = {
  pivotTableDefinition:
    "location pivotFields rowFields rowItems colFields colItems pageFields dataFields formats conditionalFormats chartFormats pivotHierarchies pivotTableStyleInfo filters rowHierarchiesUsage colHierarchiesUsage extLst",
  pivotField: "items autoSortScope extLst",
  pivotCacheDefinition:
    "cacheSource cacheFields cacheHierarchies kpis tupleCache calculatedItems calculatedMembers dimensions measureGroups maps extLst",
  cacheField: "sharedItems fieldGroup mpMap extLst",
  fieldGroup: "rangePr discretePr groupItems",
  filter: "autoFilter extLst",
};
const REQUIRED = {
  pivotTableDefinition: ["name", "cacheId", "dataCaption"],
  location: ["ref", "firstHeaderRow", "firstDataRow", "firstDataCol"],
  pageField: ["fld"],
  dataField: ["fld"],
  filter: ["fld", "type", "id"],
  filterColumn: ["colId"],
  top10: ["val"],
  dynamicFilter: ["type"],
  cacheSource: ["type"],
  cacheField: ["name"],
  field: ["x"],
  numFmt: ["numFmtId", "formatCode"],
};

function checkPart(xml) {
  const stack = [];
  const tags = /<(\/?)([\w:]+)((?:\s+[\w:]+="[^"]*")*)\s*(\/?)>/g;
  for (const [, close, name, attrs, empty] of xml.matchAll(tags)) {
    if (close) {
      assert.equal(stack.pop().name, name);
      continue;
    }
    const parent = stack.at(-1);
    // <filter val> inside of <filters> of an autoFilter is another element
    const inColumn = stack.some((x) => x.name === "filterColumn");
    const order = parent && !inColumn && ORDER[parent.name]?.split(" ");
    if (order) {
      const place = order.indexOf(name);
      assert.ok(place >= 0, `${name} in ${parent.name}`);
      assert.ok(place >= parent.place, `${name} after its place`);
      parent.place = place;
    }
    if (parent?.count != null) parent.children += 1;
    if (!inColumn || name !== "filter") {
      (REQUIRED[name] ?? []).forEach((a) =>
        assert.match(attrs, new RegExp(`\\s${a}="`), `${name} ${a}`)
      );
    }
    const count = / count="(\d+)"/.exec(attrs)?.[1];
    if (!empty)
      stack.push({
        name,
        place: 0,
        children: 0,
        count: name === "reference" ? undefined : count && Number(count),
      });
  }
  assert.equal(stack.length, 0);
  const counted = /<(\w+)[^>]* count="(\d+)"[^>]*>/g;
  assert.ok([...xml.matchAll(counted)].length > 0);
}

const MODEL = [
  "rows",
  "columns",
  "values",
  "filters",
  "fields",
  "calculatedFields",
  "options",
  "rowHeaderCaption",
  "colHeaderCaption",
  "name",
];

/** Exports, imports, compares the model and the refreshed report. */
async function roundTrip(patch, { rows, dates, expected = {} } = {}) {
  const ctx = workbook(rows, dates);
  const pivot = makePivot(ctx, patch, rows);
  const bytes = await exportToXlsx(ctx.luckysheetfile);
  const parts = {
    table: await zipText(bytes, "xl/pivotTables/pivotTable1.xml"),
    cache: await zipText(bytes, "xl/pivotCache/pivotCacheDefinition1.xml"),
    records: await zipText(bytes, "xl/pivotCache/pivotCacheRecords1.xml"),
    styles: await zipText(bytes, "xl/styles.xml"),
  };
  assert.ok(parts.table && parts.cache && parts.records);
  checkPart(parts.table);
  checkPart(parts.cache);
  const result = await importXlsx(bytes);
  const [back] = sheetByName(result, "Report").pivotTables;
  MODEL.forEach((key) =>
    assert.deepEqual(
      back[key],
      key in expected ? expected[key] : pivot[key],
      key
    )
  );
  const again = opened(result);
  const report = again.luckysheetfile.find((x) => x.name === "Report");
  assert.equal(
    core.refreshPivotTable(again, report.id, back.id).error,
    undefined
  );
  assert.deepEqual(shown(report), shown(ctx.luckysheetfile[1]));
  return { ...parts, pivot, back, report: shown(ctx.luckysheetfile[1]) };
}

const sum = { field: "Sales", aggregate: "sum" };

test("date groups: years, quarters, months and days", async () => {
  const { cache, table } = await roundTrip({
    rows: ["Date|years", "Date|quarters", "Date"],
    values: [sum],
    fields: { Date: { dateGroups: ["years", "quarters", "months"] } },
  });
  // the field shows the finest group, the others are fields of their own
  assert.match(
    cache,
    /<cacheField name="Date" [^>]*><sharedItems [^>]*containsDate="1"[^>]*minDate="2023-01-05T00:00:00" maxDate="2025-03-02T00:00:00" count="7">/
  );
  assert.match(
    cache,
    /<fieldGroup par="8" base="2"><rangePr groupBy="months" startDate="2023-01-05T00:00:00" endDate="2025-03-02T00:00:00"\/><groupItems count="14"><s v="&lt;1\/5\/2023"\/><s v="Jan"\/>/
  );
  assert.match(
    cache,
    /<cacheField name="Quarters \(Date\)" numFmtId="0" databaseField="0"><fieldGroup base="2"><rangePr groupBy="quarters"[^>]*\/><groupItems count="6">/
  );
  assert.match(
    cache,
    /<cacheField name="Years \(Date\)" [^>]*><fieldGroup base="2"><rangePr groupBy="years"[^>]*\/><groupItems count="5"><s v="&lt;1\/5\/2023"\/><s v="2023"\/><s v="2024"\/><s v="2025"\/><s v="&gt;3\/2\/2025"\/>/
  );
  assert.match(
    table,
    /<rowFields count="3"><field x="8"\/><field x="7"\/><field x="2"\/>/
  );
  const days = await roundTrip({
    rows: ["Date|months", "Date"],
    values: [sum],
    fields: { Date: { dateGroups: ["months", "days"] } },
  });
  assert.match(
    days.cache,
    /<rangePr groupBy="days"[^>]*\/><groupItems count="368">/
  );
});

test("date groups with bounds, of several days and of times", async () => {
  const bounds = await roundTrip({
    rows: ["Date"],
    values: [sum],
    fields: {
      Date: {
        dateGroups: ["years"],
        groupRange: { start: day(2023, 3, 1), end: day(2024, 12, 31) },
      },
    },
  });
  assert.match(
    bounds.cache,
    /<rangePr autoStart="0" autoEnd="0" groupBy="years" startDate="2023-03-01T00:00:00" endDate="2024-12-31T00:00:00"\/>/
  );
  assert.ok(bounds.report.some((row) => row.startsWith("<3/1/2023|35")));
  assert.ok(bounds.report.some((row) => row.startsWith(">12/31/2024|20")));

  const week = await roundTrip({
    rows: ["Date"],
    values: [sum],
    fields: {
      Date: {
        dateGroups: ["days"],
        groupRange: { start: day(2023, 1, 1), by: 7 },
      },
    },
  });
  assert.match(week.cache, /groupBy="days" [^>]*groupInterval="7"/);
  assert.ok(
    week.report.some((row) => row.startsWith("1/1/2023 - 1/7/2023|35"))
  );

  const rows = [
    ["Time", "Sales"],
    [at(day(2024, 1, 1), 9, 15, 30), 1],
    [at(day(2024, 1, 1), 21, 15, 31), 2],
    [at(day(2024, 1, 2), 9, 45), 4],
  ];
  const time = await roundTrip(
    {
      rows: ["Time|hours", "Time|minutes", "Time"],
      values: [sum],
      fields: { Time: { dateGroups: ["hours", "minutes", "seconds"] } },
    },
    { rows, dates: { 0: "yyyy-mm-dd hh:mm:ss" } }
  );
  assert.ok(time.report.some((row) => row.startsWith("9 AM|5")));
  assert.match(
    time.cache,
    /<rangePr groupBy="hours"[^>]*\/><groupItems count="26">/
  );
});

test("number groups", async () => {
  // labels and bounds as Excel writes them: "20-29", ">70"
  const { cache, report } = await roundTrip({
    rows: ["Age"],
    values: [sum],
    fields: { Age: { groupRange: { start: 20, by: 10 } } },
  });
  assert.match(
    cache,
    /<fieldGroup base="3"><rangePr autoStart="0" startNum="20" endNum="63" groupInterval="10"\/><groupItems count="7"><s v="&lt;20"\/><s v="20-29"\/>[^]*<s v="60-69"\/><s v="&gt;70"\/>/
  );
  assert.ok(report.some((row) => row.startsWith("20-29|25")));
  await roundTrip({
    columns: ["Age"],
    values: [sum],
    fields: { Age: { groupRange: { start: 30, end: 50, by: 12.5 } } },
  });
});

test("groups made by hand", async () => {
  const { cache } = await roundTrip({
    rows: ["Region|Side", "Region"],
    values: [sum],
    fields: {
      Region: {
        itemGroups: [
          {
            name: "Side",
            groups: [{ name: "Shore", items: ["s:east", "s:west"] }],
          },
        ],
      },
    },
  });
  assert.match(
    cache,
    /<cacheField name="Side" numFmtId="0" databaseField="0"><fieldGroup base="0"><discretePr count="4">(<x v="\d"\/>){4}<\/discretePr><groupItems count="3">/
  );
});

test("label filters", async () => {
  const expected = {
    equals: ["captionEqual", '<filters><filter val="East"/></filters>'],
    notEquals: [
      "captionNotEqual",
      '<customFilters><customFilter operator="notEqual" val="East"/></customFilters>',
    ],
    beginsWith: [
      "captionBeginsWith",
      '<customFilters><customFilter val="East*"/></customFilters>',
    ],
    notBeginsWith: [
      "captionNotBeginsWith",
      '<customFilters><customFilter operator="notEqual" val="East*"/></customFilters>',
    ],
    endsWith: [
      "captionEndsWith",
      '<customFilters><customFilter val="*East"/></customFilters>',
    ],
    notEndsWith: [
      "captionNotEndsWith",
      '<customFilters><customFilter operator="notEqual" val="*East"/></customFilters>',
    ],
    contains: [
      "captionContains",
      '<customFilters><customFilter val="*East*"/></customFilters>',
    ],
    notContains: [
      "captionNotContains",
      '<customFilters><customFilter operator="notEqual" val="*East*"/></customFilters>',
    ],
    greaterThan: [
      "captionGreaterThan",
      '<customFilters><customFilter operator="greaterThan" val="East"/></customFilters>',
    ],
    greaterOrEqual: [
      "captionGreaterThanOrEqual",
      '<customFilters><customFilter operator="greaterThanOrEqual" val="East"/></customFilters>',
    ],
    lessThan: [
      "captionLessThan",
      '<customFilters><customFilter operator="lessThan" val="East"/></customFilters>',
    ],
    lessOrEqual: [
      "captionLessThanOrEqual",
      '<customFilters><customFilter operator="lessThanOrEqual" val="East"/></customFilters>',
    ],
    between: [
      "captionBetween",
      '<customFilters and="1"><customFilter operator="greaterThanOrEqual" val="East"/><customFilter operator="lessThanOrEqual" val="North"/></customFilters>',
    ],
    notBetween: [
      "captionNotBetween",
      '<customFilters><customFilter operator="lessThan" val="East"/><customFilter operator="greaterThan" val="North"/></customFilters>',
    ],
  };
  for (const [op, [type, xml]] of Object.entries(expected)) {
    const two = op.toLowerCase().endsWith("between");
    const { table } = await roundTrip({
      rows: ["Region"],
      values: [sum],
      fields: {
        Region: {
          labelFilter: {
            op,
            value: "East",
            ...(two ? { value2: "North" } : {}),
          },
        },
      },
    });
    assert.ok(
      table.includes(
        `<filter fld="0" type="${type}" evalOrder="-1" id="1" stringValue1="East"${two ? ' stringValue2="North"' : ""}><autoFilter ref="A1"><filterColumn colId="0">${xml}</filterColumn></autoFilter></filter>`
      ),
      op
    );
  }
  const wild = await roundTrip({
    rows: ["Region"],
    values: [sum],
    fields: { Region: { labelFilter: { op: "equals", value: "?ast" } } },
  });
  assert.match(wild.table, /<customFilter val="\?ast"\/>/);
});

test("value filters and Top 10", async () => {
  const values = [sum, { field: "Cost", aggregate: "max" }];
  for (const [op, type, two] of [
    ["equals", "valueEqual"],
    ["notEquals", "valueNotEqual"],
    ["greaterThan", "valueGreaterThan"],
    ["greaterOrEqual", "valueGreaterThanOrEqual"],
    ["lessThan", "valueLessThan"],
    ["lessOrEqual", "valueLessThanOrEqual"],
    ["between", "valueBetween", 30],
    ["notBetween", "valueNotBetween", 30],
  ]) {
    const { table } = await roundTrip({
      rows: ["Region"],
      values,
      fields: {
        Region: {
          valueFilter: {
            op,
            valueIndex: 1,
            value: 9,
            ...(two ? { value2: two } : {}),
          },
        },
      },
    });
    assert.match(
      table,
      new RegExp(`type="${type}" evalOrder="-1" id="1" iMeasureFld="1"`)
    );
    assert.match(table, /<pivotField axis="axisRow"[^>]* measureFilter="1"/);
  }
  const top = await roundTrip({
    rows: ["Region"],
    values,
    fields: { Region: { valueFilter: { op: "top", valueIndex: 0, value: 2 } } },
  });
  assert.match(
    top.table,
    /<filter fld="0" type="count" evalOrder="-1" id="1" iMeasureFld="0"><autoFilter ref="A1"><filterColumn colId="0"><top10 val="2" filterVal="2"\/>/
  );
  const percent = await roundTrip({
    rows: ["Region"],
    values,
    fields: {
      Region: {
        valueFilter: {
          op: "bottom",
          valueIndex: 0,
          value: 30,
          unit: "percent",
        },
      },
    },
  });
  assert.match(
    percent.table,
    /type="percent"[^]*<top10 top="0" percent="1" val="30"/
  );
  // North 5 and East 30 are the first to reach 30 % of 145
  assert.ok(percent.report.includes("North|5|1"));
  assert.ok(percent.report.includes("South|40|12"));
  assert.ok(!percent.report.some((row) => row.startsWith("West")));
  const total = await roundTrip({
    rows: ["Region"],
    values,
    fields: {
      Region: {
        valueFilter: { op: "top", valueIndex: 0, value: 100, unit: "sum" },
      },
    },
  });
  assert.match(total.table, /type="sum"/);
  assert.ok(
    !total.report.some(
      (row) => row.startsWith("East") || row.startsWith("North")
    )
  );
});

test("date filters", async () => {
  const { table, report } = await roundTrip({
    rows: ["Date"],
    values: [sum],
    fields: {
      Date: {
        dateFilter: {
          op: "between",
          value: day(2024, 1, 1),
          value2: day(2024, 12, 31),
        },
      },
    },
  });
  assert.match(
    table,
    /<filter fld="2" type="dateBetween" evalOrder="-1" id="1"><autoFilter ref="A1"><filterColumn colId="0"><customFilters and="1"><customFilter operator="greaterThanOrEqual" val="45292"\/><customFilter operator="lessThanOrEqual" val="45657"\/>/
  );
  assert.ok(report.includes("Grand Total|70"));
  for (const op of [
    "equals",
    "notEquals",
    "before",
    "beforeOrEqual",
    "after",
    "afterOrEqual",
  ]) {
    await roundTrip({
      rows: ["Date"],
      values: [sum],
      fields: { Date: { dateFilter: { op, value: day(2024, 5, 18) } } },
    });
  }
  const may = await roundTrip({
    rows: ["Date"],
    values: [sum],
    fields: { Date: { dateFilter: { op: "period", period: "M5" } } },
  });
  assert.match(may.table, /type="M5"[^]*<dynamicFilter type="M5"\/>/);
  assert.ok(may.report.includes("Grand Total|50"));
});

test("several filters of a field", async () => {
  const { table } = await roundTrip({
    rows: ["Region"],
    values: [sum],
    fields: {
      Region: {
        hiddenItems: ["s:north"],
        labelFilter: { op: "contains", value: "t" },
        valueFilter: { op: "greaterThan", valueIndex: 0, value: 30 },
      },
    },
  });
  assert.match(table, /multipleFieldFilters="1"/);
  assert.match(table, /<filters count="2">/);
  assert.match(table, /includeNewItemsInFilter="1"/);
});

test("report filters: one item, several, all", async () => {
  const one = await roundTrip({
    rows: ["Region"],
    values: [sum],
    filters: [{ field: "Product", selected: ["s:cup"] }, { field: "Closed" }],
  });
  assert.match(
    one.table,
    /<pageFields count="2"><pageField fld="1" item="1" hier="-1"\/><pageField fld="6" hier="-1"\/>/
  );
  assert.match(one.table, /rowPageCount="2" colPageCount="1"/);
  const several = await roundTrip({
    rows: ["Region"],
    values: [sum],
    filters: [{ field: "Product", selected: ["s:book", "s:pen"] }],
  });
  assert.match(
    several.table,
    /multipleItemSelectionAllowed="1"[^>]*><items count="4"><item x="0"\/><item x="1" h="1"\/><item x="2"\/>/
  );
});

test("number formats of value fields", async () => {
  const { table, styles } = await roundTrip({
    rows: ["Region"],
    values: [
      { ...sum, numberFormat: "#,##0.00" },
      { ...sum, name: "In euros", numberFormat: '#,##0.0 "€"' },
      { ...sum, name: "Share", showAs: "percentOfGrandTotal" },
      {
        ...sum,
        name: "Raw share",
        showAs: "percentOfGrandTotal",
        numberFormat: "General",
      },
    ],
  });
  const id =
    /<numFmt numFmtId="(\d+)" formatCode="#,##0.0 &quot;€&quot;"\/>/.exec(
      styles
    )?.[1];
  assert.ok(Number(id) >= 164);
  assert.match(
    table,
    /<dataField name="Sum of Sales" fld="4" baseField="0" baseItem="0" numFmtId="4"\/>/
  );
  assert.match(table, new RegExp(`name="In euros"[^>]* numFmtId="${id}"`));
  assert.match(
    table,
    /name="Share"[^>]* showDataAs="percentOfTotal"[^>]* numFmtId="10"/
  );
  assert.match(table, /name="Raw share"[^>]* baseItem="0"\/>/);
});

test("sorting: labels, by value, source order and by hand", async () => {
  const sorted = (settings) => ({
    rows: ["Region", "Product"],
    values: [sum],
    fields: { Region: settings },
  });
  const desc = await roundTrip(sorted({ sort: "desc" }));
  assert.match(
    desc.table,
    /<pivotField axis="axisRow"[^>]* sortType="descending"[^>]*><items count="5"><item x="3"\/><item x="2"\/><item x="1"\/><item x="0"\/>/
  );
  const value = await roundTrip(sorted({ sort: "desc", sortByValue: 0 }));
  assert.match(
    value.table,
    /<\/items><autoSortScope><pivotArea dataOnly="0" outline="0" fieldPosition="0"><references count="1"><reference field="4294967294" count="1" selected="0"><x v="0"\/>/
  );
  const order = ["s:south", "s:east", "s:west", "s:north"];
  const hand = await roundTrip(sorted({ itemOrder: order }));
  assert.match(
    hand.table,
    /<items count="5"><item x="2"\/><item x="0"\/><item x="3"\/><item x="1"\/>/
  );
  assert.doesNotMatch(hand.table.split("</pivotField>")[0], /sortType/);
  // the order of the source is one made by hand in Excel
  await roundTrip(sorted({ sort: "none" }), {
    expected: {
      fields: {
        Region: { itemOrder: ["s:east", "s:west", "s:north", "s:south"] },
      },
    },
  });
});

test("layout, subtotals, grand totals and labels", async () => {
  const layouts = [
    ["compact", "top"],
    ["compact", "bottom"],
    ["compact", "off"],
    ["outline", "top"],
    ["outline", "bottom"],
    ["outline", "off"],
    ["tabular", "top"],
    ["tabular", "bottom"],
    ["tabular", "off"],
  ];
  for (const [layout, subtotals] of layouts) {
    await roundTrip({
      rows: ["Region", "Product"],
      columns: ["Closed"],
      values: [sum],
      options: {
        layout,
        subtotals,
        ...(layout === "compact" ? {} : { repeatLabels: true }),
      },
    });
  }
  // Excel's files: rowGrandTotals="0" has no Grand Total row,
  // colGrandTotals="0" no Grand Total column
  const row = await roundTrip({
    rows: ["Region"],
    columns: ["Product"],
    values: [sum],
    options: { grandTotalRow: false },
  });
  assert.match(row.table, / rowGrandTotals="0"/);
  assert.doesNotMatch(row.table, /colGrandTotals/);
  const column = await roundTrip({
    rows: ["Region"],
    columns: ["Product"],
    values: [sum],
    options: { grandTotalColumn: false },
  });
  assert.match(column.table, / colGrandTotals="0"/);
  const field = await roundTrip({
    rows: ["Region", "Product", "Closed"],
    values: [sum],
    fields: {
      Region: { subtotalFunctions: ["average", "count"], caption: "Area" },
      Product: { subtotal: false, itemCaptions: { "s:pen": "Pens" } },
    },
    options: { grandTotalCaption: "Everything" },
    rowHeaderCaption: "Where",
  });
  assert.match(
    field.table,
    /<pivotField name="Area"[^>]* defaultSubtotal="0" avgSubtotal="1" countASubtotal="1"/
  );
  assert.ok(field.report.includes("East Average|15"));
  assert.ok(field.report.includes("East Count|2"));
  assert.ok(field.report.includes("Everything|145"));
  const collapsed = await roundTrip({
    rows: ["Region", "Product"],
    values: [sum],
    fields: { Region: { collapsedItems: ["s:west"] } },
  });
  assert.match(collapsed.table, /<item x="3" sd="0"\/>/);
  assert.ok(collapsed.report.includes("West|70"));
});

test("several values: on columns, on rows and among the fields", async () => {
  const values = [sum, { field: "Cost", aggregate: "sum" }];
  const columns = await roundTrip({ rows: ["Region"], values });
  assert.match(columns.table, /firstHeaderRow="0" firstDataRow="1"/);
  assert.match(
    columns.table,
    /<colItems count="2"><i><x\/><\/i><i i="1"><x v="1"\/><\/i><\/colItems>/
  );
  const rows = await roundTrip({
    rows: ["Region"],
    columns: ["Product"],
    values,
    options: { valuesOnRows: true },
  });
  assert.match(rows.table, / dataOnRows="1"/);
  for (const layout of ["compact", "outline", "tabular"]) {
    const first = await roundTrip({
      rows: ["Region", "Product"],
      values,
      options: { layout, valuesOnRows: true, valuesPosition: 0 },
    });
    assert.match(
      first.table,
      /<rowFields count="3"><field x="-2"\/><field x="0"\/><field x="1"\/>/
    );
    assert.ok(first.report.some((r) => r.startsWith("Total Sum of Cost")));
  }
  await roundTrip({
    rows: ["Region"],
    columns: ["Product", "Closed"],
    values,
    options: { valuesPosition: 1 },
  });
});

test("show values as", async () => {
  const base = { ...sum, baseField: "Region" };
  const cases = [
    [{ ...sum, showAs: "percentOfColumnTotal" }, 'showDataAs="percentOfCol"'],
    [{ ...sum, showAs: "percentOfRowTotal" }, 'showDataAs="percentOfRow"'],
    [{ ...sum, showAs: "index" }, 'showDataAs="index"'],
    [
      { ...base, showAs: "difference", baseItem: "(previous)" },
      'showDataAs="difference" baseField="0" baseItem="1048828"',
    ],
    [
      { ...base, showAs: "percentDifference", baseItem: "(next)" },
      'showDataAs="percentDiff" baseField="0" baseItem="1048829"',
    ],
    [
      { ...base, showAs: "percentOf", baseItem: "North" },
      'showDataAs="percent" baseField="0" baseItem="1"',
    ],
    [
      { ...base, showAs: "runningTotal" },
      'showDataAs="runTotal" baseField="0"',
    ],
    ...[
      ["percentOfRunningTotal", "percentOfRunningTotal", base],
      ["percentOfParentRow", "percentOfParentRow", sum],
      ["percentOfParentColumn", "percentOfParentCol", sum],
      ["percentOfParent", "percentOfParent", base],
      ["rankAscending", "rankAscending", base],
      ["rankDescending", "rankDescending", base],
    ].map(([showAs, xml, v]) => [
      { ...v, showAs },
      `<x14:dataField pivotShowAs="${xml}"/>`,
    ]),
  ];
  for (const [value, xml] of cases) {
    const { table } = await roundTrip({
      rows: ["Region", "Product"],
      columns: ["Closed"],
      values: [value],
    });
    assert.ok(table.includes(xml), xml);
  }
});

test("options, style and calculated fields", async () => {
  const { table } = await roundTrip({
    rows: ["Region"],
    columns: ["Product"],
    values: [sum, { field: "Margin", aggregate: "sum" }],
    calculatedFields: [
      { name: "Profit", formula: "Sales-Cost" },
      { name: "Margin", formula: "ROUND(Profit/'Sales',2)" },
    ],
    options: {
      emptyText: "–",
      errorText: "n/a",
      preserveFormatting: false,
      autoRefresh: true,
      fieldHeaders: false,
      style: {
        name: "PivotStyleMedium9",
        rowStripes: true,
        columnHeaders: false,
      },
    },
  });
  assert.match(
    table,
    /<pivotTableStyleInfo name="PivotStyleMedium9" showRowHeaders="1" showColHeaders="0" showRowStripes="1" showColStripes="0" showLastColumn="1"\/>/
  );
  assert.match(table, /errorCaption="n\/a" showError="1" missingCaption="–"/);
  const none = await roundTrip({
    rows: ["Region"],
    values: [sum],
    options: { style: { name: "" } },
  });
  assert.match(none.table, /<pivotTableStyleInfo showRowHeaders="1"/);
});

test("blanks, errors, long and special texts", async () => {
  const rows = [
    ["Key", "Sales"],
    ["a & <b>", 1],
    [null, 2],
    ["#N/A", 4],
    [12.5, 8],
    [true, 16],
    ["x".repeat(300), 32],
  ];
  const { cache, records } = await roundTrip(
    { rows: ["Key"], values: [sum] },
    { rows, dates: {} }
  );
  assert.match(
    cache,
    /<sharedItems containsBlank="1" containsMixedTypes="1" containsNumber="1" minValue="12.5" maxValue="12.5" count="6" longText="1">/
  );
  assert.match(cache, /<e v="#N\/A"\/>/);
  assert.match(records, /<pivotCacheRecords [^>]*count="6">/);
});

test("the names of Σ Values and of subtotals, the classic layout", async () => {
  const values = [sum, { field: "Cost", aggregate: "sum" }];
  // Excel's file two-data-fields.xlsx: firstHeaderRow 1, firstDataRow 2
  const row = await roundTrip({
    rows: ["Region"],
    values,
    options: { valuesRow: true, valuesCaption: "Figures" },
  });
  assert.match(row.table, /firstHeaderRow="1" firstDataRow="2"/);
  assert.match(row.table, / dataCaption="Figures"/);
  assert.doesNotMatch(row.table, /hideValuesRow/);
  assert.equal(row.report[5], "|Figures");
  assert.equal(row.report[6], "Row Labels|Sum of Sales|Sum of Cost");
  const plain = await roundTrip({ rows: ["Region"], values });
  assert.match(plain.table, /<x14:pivotTableDefinition hideValuesRow="1"\/>/);
  // pivottable_string_field_filter.xlsx: firstHeaderRow and firstDataRow 2
  const classic = await roundTrip({
    rows: ["Region", "Product"],
    values: [sum],
    options: { classic: true, layout: "tabular" },
  });
  assert.match(classic.table, / gridDropZones="1"/);
  assert.match(classic.table, /firstHeaderRow="2" firstDataRow="2"/);
  assert.equal(classic.report[5], "Sum of Sales");
  assert.equal(classic.report[6], "Region|Product|Total");
  const named = await roundTrip({
    rows: ["Region", "Product"],
    values: [sum],
    fields: { Region: { subtotalCaption: "All of ?" } },
    options: { subtotals: "bottom" },
  });
  assert.match(named.table, / subtotalCaption="All of \?"/);
  assert.ok(named.report.includes("All of East|30"));
});

test("columns fitted on update", async () => {
  const report = { rows: ["Region"], values: [sum] };
  const { table } = await roundTrip(report);
  assert.match(table, / useAutoFormatting="1"/);
  const kept = await roundTrip({
    ...report,
    options: { autofitColumns: false },
  });
  assert.doesNotMatch(kept.table, /useAutoFormatting/);
});

test("values of an item without records", async () => {
  // PivotMixedDataTypesInTableColumn, saved by Excel: #NULL! where there is no
  // value to compare, nothing where there is none to compare with
  const { report } = await roundTrip({
    rows: ["Region"],
    columns: ["Product"],
    values: [
      { ...sum, showAs: "percentOf", baseField: "Region", baseItem: "North" },
    ],
  });
  assert.equal(report[7], "East||#NULL!||600.00%");
  assert.equal(report[8], "North||100.00%||100.00%");
});

test("groups counted as values", async () => {
  const { table, report } = await roundTrip({
    rows: ["Region"],
    values: [
      { field: "Date|years", aggregate: "count" },
      { field: "Region|Side", aggregate: "count" },
    ],
    fields: {
      Date: { dateGroups: ["years", "days"] },
      Region: {
        itemGroups: [
          { name: "Side", groups: [{ name: "Shore", items: ["s:east"] }] },
        ],
      },
    },
  });
  assert.match(table, /<dataField [^>]*fld="8"/);
  assert.ok(report.includes("East|2|2"));
});
