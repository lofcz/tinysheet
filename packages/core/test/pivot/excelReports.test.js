import { input, makeContext } from "../formula/helpers";
import { getCellError } from "../../src/modules/errorChecking";
import { getCircularReferences } from "../../src/modules/formulaHelper";
import {
  createPivotTable,
  deletePivotTable,
  findPivotTable,
  pivotAt,
  pivotDateGroupPatch,
  pivotInRange,
  pivotMoveField,
  pivotTogglePatch,
  refreshPivotTable,
  updatePivotTable,
} from "../../src/modules/pivot";

/** What Excel's reports can say, and PivotTables of Excel's files need. */
const ROWS = [
  ["Region", "Product", "Day", "Age", "Sales", "Cost"],
  ["East", "Pen", "2023-01-05", 21, 10, 4],
  ["East", "Book", "2023-05-17", 34, 20, 9],
  ["West", "Pen", "2024-05-18", 45, 30, 11],
  ["West", "Book", "2024-11-02", 38, 40, 25],
  ["North", "Cup", "2025-02-28", 63, 5, 1],
];
const SUM = { field: "Sales", aggregate: "sum" };
const COST = { field: "Cost", aggregate: "sum" };
const REGION = { rows: ["Region"], values: [SUM] };

function setup(patch, { rows = ROWS, below = 0 } = {}) {
  const ctx = makeContext({ rows: 60, cols: 12 });
  rows.forEach((row, r) =>
    row.forEach((v, c) => input(ctx, `${"ABCDEF"[c]}${r + 1}`, String(v)))
  );
  const source = {
    sheetId: "id_1",
    range: {
      row: [0, rows.length - 1 + below],
      column: [0, rows[0].length - 1],
    },
  };
  const { pivot } = createPivotTable(ctx, source, {
    newSheet: false,
    sheetId: "id_2",
    anchor: { r: 2, c: 0 },
  });
  const update = (change) =>
    updatePivotTable(ctx, "id_2", pivot.id, change).error;
  expect(update(patch)).toBeUndefined();
  const now = () => findPivotTable(ctx, "id_2", pivot.id);
  const report = () => {
    const { row, column } = now().output;
    return ctx.luckysheetfile[1].data.slice(row[0], row[1] + 1).map((cells) =>
      cells
        .slice(column[0], column[1] + 1)
        .map((c) => {
          if (c?.v == null) return "";
          return String(typeof c.v === "number" ? (c.m ?? c.v) : c.v);
        })
        .join("|")
    );
  };
  return { ctx, id: pivot.id, now, update, report };
}
const reportOf = (patch, more) => setup(patch, more).report();
/** The rows between the header and the grand total. */
const items = (patch, more) => reportOf(patch, more).slice(1, -1);

describe("groups", () => {
  test("numbers between bounds, the rest below and above", () => {
    const Age = { groupRange: { start: 30, end: 50, by: 10 } };
    expect(items({ rows: ["Age"], values: [SUM], fields: { Age } })).toEqual([
      "<30|10",
      "30-39|60",
      "40-49|30",
      ">60|5",
    ]);
  });
  test("several days", () => {
    const Day = { dateGroups: ["days"], groupRange: { by: 7 } };
    expect(items({ rows: ["Day"], values: [SUM], fields: { Day } })).toEqual([
      "1/5/2023 - 1/11/2023|10",
      "5/11/2023 - 5/17/2023|20",
      "5/16/2024 - 5/22/2024|30",
      "10/31/2024 - 11/6/2024|40",
      "2/27/2025 - 3/5/2025|5",
    ]);
  });
  test("made by hand: items in no group stay themselves", () => {
    const groups = [{ name: "Sides", items: ["s:east", "s:west"] }];
    const Region = { itemGroups: [{ name: "Part", groups }] };
    expect(
      items({
        rows: ["Region|Part", "Region"],
        values: [SUM],
        fields: { Region },
      })
    ).toEqual(["North|5", "North|5", "Sides|100", "East|30", "West|70"]);
  });
  test("other groups forget what was chosen of the old ones", () => {
    const { now, update } = setup({
      rows: ["Day"],
      values: [SUM],
      fields: { Day: { dateGroups: ["years"], hiddenItems: ["y:2023"] } },
    });
    update(pivotDateGroupPatch(now(), "Day", ["months"]));
    expect(now().fields.Day.hiddenItems).toBeUndefined();
  });
  test("the values of a group level are named after it", () => {
    const [header, east] = reportOf({
      rows: ["Region"],
      values: [{ field: "Day|years", aggregate: "count" }],
      fields: { Day: { dateGroups: ["years", "days"] } },
    });
    expect(header).toBe("Row Labels|Count of Years (Day)");
    expect(east).toBe("East|2");
  });
});

describe("values", () => {
  test("calculated fields work with the totals", () => {
    const calculatedFields = [{ name: "Share", formula: "Cost/Sales*100" }];
    expect(
      items({
        rows: ["Region"],
        values: [{ field: "Share", aggregate: "sum", numberFormat: "0.0" }],
        calculatedFields,
      })
    ).toEqual(["East|43.3", "North|20.0", "West|51.4"]);
  });
  test.each([
    ["percentOf", "42.86% 7.14% 100.00%"],
    ["runningTotal", "30 35 105"],
    ["percentOfRunningTotal", "28.57% 33.33% 100.00%"],
    ["percentOfParentRow", "28.57% 4.76% 66.67%"],
    ["rankAscending", "2 1 3"],
    ["rankDescending", "2 3 1"],
    ["index", "1 1 1"],
  ])("shown as %s", (showAs, expected) => {
    const value = { ...SUM, showAs, baseField: "Region", baseItem: "West" };
    const shown = items({ rows: ["Region"], values: [value] });
    expect(shown.map((x) => x.split("|")[1]).join(" ")).toBe(expected);
  });
  // PivotMixedDataTypesInTableColumn.xlsx, saved by Excel
  test("a share of nothing", () => {
    const value = {
      ...SUM,
      showAs: "percentOf",
      baseField: "Region",
      baseItem: "North",
    };
    const [, , east, north] = reportOf({
      rows: ["Region"],
      columns: ["Product"],
      values: [value],
    });
    expect(east).toBe("East||#NULL!||600.00%");
    expect(north).toBe("North||100.00%||100.00%");
  });
  test("Σ Values before a field of its axis", () => {
    const { now, update, report } = setup({
      rows: ["Region"],
      values: [SUM, COST],
      options: { valuesOnRows: true },
    });
    update(
      pivotMoveField(
        now(),
        "Region",
        { area: "rows", index: 0 },
        { area: "rows", index: 2 }
      )
    );
    expect(now().options.valuesPosition).toBe(0);
    expect(report().slice(1)).toEqual([
      "Sum of Sales|",
      "East|30",
      "North|5",
      "West|70",
      "Sum of Cost|",
      "East|13",
      "North|1",
      "West|36",
      "Total Sum of Sales|105",
      "Total Sum of Cost|50",
    ]);
  });
});

describe("items", () => {
  test("collapsed ones hide what is below them", () => {
    const { ctx, now, update, report } = setup({
      rows: ["Region", "Product"],
      values: [SUM],
      fields: { Region: { collapsedItems: ["s:west"] } },
    });
    expect(ctx).toBeDefined();
    expect(report().slice(-2)).toEqual(["West|70", "Grand Total|105"]);
    update(pivotTogglePatch(now(), "Region", "s:west"));
    expect(report().slice(-4, -1)).toEqual(["West|70", "Book|40", "Pen|30"]);
  });
  test("items in the order of the source have one place in every group", () => {
    const rows = [
      ["Region", "Product", "Sales"],
      ["East", "Pen", 1],
      ["East", "Book", 2],
      ["West", "Book", 3],
      ["West", "Pen", 4],
    ];
    const fields = { Product: { sort: "none" } };
    expect(
      items({ rows: ["Region", "Product"], values: [SUM], fields }, { rows })
    ).toEqual(["East|3", "Pen|1", "Book|2", "West|7", "Pen|4", "Book|3"]);
  });
  test("empty rows below the source are one blank item", () => {
    expect(items(REGION, { below: 3 }).pop()).toBe("(blank)|");
  });
  test("equal values are in the order of the labels, downwards as well", () => {
    const rows = [
      ["Key", "Sales"],
      ["a", 1],
      ["b", 1],
      ["c", 2],
    ];
    const Key = { sort: "desc", sortByValue: 0 };
    expect(
      items({ rows: ["Key"], values: [SUM], fields: { Key } }, { rows })
    ).toEqual(["c|2", "b|1", "a|1"]);
  });
  test.each([
    [{ valueFilter: { op: "top", value: 60, unit: "percent" } }, "West"],
    [{ valueFilter: { op: "top", value: 80, unit: "sum" } }, "East West"],
    [
      { valueFilter: { op: "notBetween", value: 10, value2: 40 } },
      "North West",
    ],
    [
      { labelFilter: { op: "notBetween", value: "F", value2: "P" } },
      "East West",
    ],
    [{ labelFilter: { op: "notEndsWith", value: "st" } }, "North"],
  ])("filter %j", (Region, expected) => {
    if (Region.valueFilter) Region.valueFilter.valueIndex = 0;
    const shown = items({ ...REGION, fields: { Region } });
    expect(shown.map((x) => x.split("|")[0]).join(" ")).toBe(expected);
  });
  test("dates before a day", () => {
    const Day = { dateFilter: { op: "before", value: 45292 } };
    expect(
      items({ rows: ["Day"], values: [SUM], fields: { Day } }).map(
        (x) => x.split("|")[1]
      )
    ).toEqual(["10", "20"]);
  });
  test("filters outside the report count when slicers use them", () => {
    const hiddenItems = ["s:pen"];
    const Product = { hiddenItems, sliced: true };
    expect(reportOf({ ...REGION, fields: { Product } }).pop()).toBe(
      "Grand Total|65"
    );
    expect(
      reportOf({ ...REGION, fields: { Product: { hiddenItems } } }).pop()
    ).toBe("Grand Total|105");
  });
});

describe("the look of a report", () => {
  // pivottable_string_field_filter.xlsx and two-data-fields.xlsx of Excel
  test("the classic layout and the row of Σ Values", () => {
    expect(
      reportOf({ ...REGION, options: { classic: true, layout: "tabular" } })
    ).toEqual([
      "Sum of Sales|",
      "Region|Total",
      "East|30",
      "North|5",
      "West|70",
      "Grand Total|105",
    ]);
    expect(
      reportOf({
        rows: ["Region"],
        values: [SUM, COST],
        options: { valuesRow: true, valuesCaption: "Figures" },
      }).slice(0, 2)
    ).toEqual(["|Figures|", "Row Labels|Sum of Sales|Sum of Cost"]);
  });
  test("subtotals of several functions, and with a name", () => {
    const report = reportOf({
      rows: ["Region", "Product"],
      values: [SUM],
      fields: { Region: { subtotalFunctions: ["average", "max"] } },
    });
    expect(report).toEqual(
      expect.arrayContaining(["East|", "East Average|15", "East Max|20"])
    );
    expect(
      reportOf({
        rows: ["Region", "Product"],
        values: [SUM],
        fields: { Region: { subtotalCaption: "? altogether" } },
        options: { subtotals: "bottom" },
      })
    ).toContain("East altogether|30");
  });
});

describe("where a report can be", () => {
  test("a field the source lost goes, the others stay", () => {
    const { ctx, id, report } = setup({
      rows: ["Region", "Product"],
      values: [SUM],
    });
    input(ctx, "B1", "Article");
    expect(refreshPivotTable(ctx, "id_2", id).error).toBeUndefined();
    expect(report()).toContain("East|30");
  });
  test("not over read-only cells", () => {
    const { ctx, update } = setup(REGION);
    ctx.luckysheetfile[1].config = { rowReadOnly: { 8: 1 } };
    expect(update({ rows: ["Region", "Product"] })).toBe("location");
    expect(update({ options: { grandTotalRow: false } })).toBeUndefined();
  });
});

describe("the sheet around a report", () => {
  /** Every character is 7 wide. */
  const measure = { width: (cell) => String(cell.m ?? cell.v).length * 7 };
  const fitted = (patch, before = {}) => {
    const { ctx, id, update } = setup(REGION);
    const sheet = ctx.luckysheetfile[1];
    sheet.config = { columnlen: { 0: 30, 1: 200 }, ...before };
    expect(update(patch)).toBeUndefined();
    // a title above the report doesn't widen its column
    input(ctx, "A1", "Sales of the last years by region", "id_2");
    const { error } = refreshPivotTable(ctx, "id_2", id, { measure });
    expect(error).toBeUndefined();
    return sheet.config.columnlen;
  };
  test("its columns fit the texts and the drop-down buttons", () => {
    // "Row Labels" and "Grand Total"; "Sum of Sales" has no button
    expect(fitted({})).toEqual({ 0: 94, 1: 90 });
    const fields = { Region: { collapsedItems: [] } };
    const rows = ["Region", "Product"];
    const layout = "tabular";
    expect(fitted({ rows, fields, options: { layout } })).toEqual({
      0: 83,
      1: 73,
      2: 90,
    });
  });
  test("they keep their widths when the option is off, or hidden", () => {
    expect(fitted({ options: { autofitColumns: false } })).toEqual({
      0: 30,
      1: 200,
    });
    expect(fitted({}, { colhidden: { 1: 0 } })).toEqual({ 0: 94, 1: 200 });
  });
  test("grouped years are texts, as in Excel, without an error mark", () => {
    const { ctx, now } = setup({
      rows: ["Day"],
      values: [SUM],
      fields: { Day: { dateGroups: ["years"] } },
    });
    const { row } = now().output;
    expect(ctx.luckysheetfile[1].data[row[0] + 1][0].v).toBe("2023");
    expect(getCellError(ctx, row[0] + 1, 0, "id_2")).toBeNull();
    ctx.luckysheetfile[1].data[40][5] = { v: "2023", m: "2023" };
    expect(getCellError(ctx, 40, 5, "id_2")).toEqual({ rule: "numberAsText" });
  });
  // the cell C2 of cx_s.xlsx, saved by Excel, is beside the report filters
  test("cells beside the report filters aren't part of it", () => {
    const { ctx, id, update } = setup({
      rows: ["Region"],
      columns: ["Product"],
      values: [SUM],
    });
    input(ctx, "D1", "note", "id_2");
    input(ctx, "E1", '=GETPIVOTDATA("Sales",A4,"Region","East")', "id_2");
    const Day = { field: "Day" };
    expect(update({ filters: [Day] })).toBeUndefined();
    expect(refreshPivotTable(ctx, "id_2", id)).toEqual({});
    const { data } = ctx.luckysheetfile[1];
    expect(data[0].slice(0, 4).map((c) => c?.v)).toEqual([
      "Day",
      "(All)",
      undefined,
      "note",
    ]);
    // it reads the report without being in it: no circular reference
    expect(data[0][4].v).toBe(30);
    expect(getCircularReferences(ctx)).toEqual([]);
    expect(pivotAt(ctx, "id_2", 0, 1)?.id).toBe(id);
    expect(pivotAt(ctx, "id_2", 0, 3)).toBeNull();
    expect(
      pivotInRange(ctx, "id_2", { row: [0, 0], column: [2, 3] })
    ).toBeNull();
    deletePivotTable(ctx, "id_2", id);
    expect(data[0][3].v).toBe("note");
  });
});
