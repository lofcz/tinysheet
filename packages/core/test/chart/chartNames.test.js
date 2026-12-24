import { makeContext, input } from "../formula/helpers";
import {
  chartRangeToText,
  getChartDataRange,
  getChartReferencedSheetIds,
  namedChartRange,
  parseChartRange,
  remapDuplicatedCharts,
  resolveChartModel,
  resolveChartRange,
  seriesFormula,
  setSeriesValues,
} from "../../src";
import { deleteDefinedName, saveDefinedName } from "../../src/modules/names";
import { deleteRowCol, insertRowCol } from "../../src/modules/rowcol";

/** A: labels, B: values 10, 20, 30, 40; D1: how many of them count. */
function setup() {
  const ctx = makeContext({ rows: 20, cols: 8 });
  ["a", "b", "c", "d"].forEach((label, i) => {
    input(ctx, `A${i + 1}`, label);
    input(ctx, `B${i + 1}`, `${(i + 1) * 10}`);
  });
  input(ctx, "D1", "2");
  const defined = new Set();
  const define = (name, refersTo, scope = null) => {
    const previous = defined.has(name) ? { name, scope } : undefined;
    defined.add(name);
    expect(saveDefinedName(ctx, { name, refersTo, scope }, previous)).toBe(
      null
    );
  };
  define("Sales", "=OFFSET(Sheet1!$B$1,0,0,Sheet1!$D$1,1)");
  define("Labels", "=Sheet1!$A$1:$A$4");
  const series = {
    values: namedChartRange("Sales"),
    categories: namedChartRange("Labels"),
  };
  const chart = { id: "c", type: "column", series: [series] };
  ctx.luckysheetfile[0].charts = [chart];
  const live = () => ctx.luckysheetfile[0].charts[0];
  const values = () => resolveChartModel(ctx, live()).series[0].values;
  return { ctx, live, values, define };
}

describe("chart references to defined names", () => {
  it("plot the cells the name refers to now", () => {
    const { ctx, values, live, define } = setup();
    expect(values()).toEqual([10, 20]);
    input(ctx, "D1", "4");
    expect(values()).toEqual([10, 20, 30, 40]);
    expect(resolveChartRange(ctx, live().series[0].values)).toEqual({
      sheetId: "id_1",
      row: [0, 3],
      column: [1, 1],
    });
    expect(resolveChartModel(ctx, live()).categories).toEqual([
      "a",
      "b",
      "c",
      "d",
    ]);
    define("Sales", "=(Sheet1!$B$1,Sheet1!$B$3:$B$4)");
    expect(values()).toEqual([10, 30, 40]);
    define("Sales", "=CHOOSE(2,Sheet1!$A$1:$A$4,Sheet1!$B$2:$B$3)");
    expect(values()).toEqual([20, 30]);
  });

  it("plot the values of a formula", () => {
    const { values, define, ctx, live } = setup();
    define("Sales", "={3,1,2}");
    expect(values()).toEqual([3, 1, 2]);
    define("Sales", "=CHOOSE({1,2,3},0,Sheet1!$B$2,-Sheet1!$B$2)");
    expect(values()).toEqual([0, 20, -20]);
    define("Labels", '={"x";"y"}');
    expect(resolveChartModel(ctx, live()).categories).toEqual(["x", "y"]);
  });

  it("leave out hidden rows", () => {
    const { ctx, live } = setup();
    ctx.luckysheetfile[0].config = { rowhidden: { 0: 0 } };
    expect(resolveChartModel(ctx, live()).hiddenPoints).toEqual([true]);
  });

  it("read as names, and what is typed becomes one", () => {
    const { ctx, live, define } = setup();
    expect(seriesFormula(ctx, live(), 0)).toBe("=SERIES(,Labels,Sales,1)");
    define("Own", "=Sheet1!$B$1:$B$2", "id_1");
    const own = namedChartRange("Own", "id_1");
    expect(parseChartRange(ctx, "=Sheet1!Own", "id_1")).toEqual(own);
    expect(chartRangeToText(ctx, own)).toBe("Sheet1!Own");
    // a sheet before a name of the workbook is where it is looked for first
    expect(parseChartRange(ctx, "Sheet1!Sales", "id_1")).toEqual(
      namedChartRange("Sales")
    );
    expect(parseChartRange(ctx, "[0]!Sales", "id_1")).toEqual(
      namedChartRange("Sales")
    );
    expect(parseChartRange(ctx, "Nothing", "id_1")).toBe(null);
    const series = live().series[0];
    expect(setSeriesValues(ctx, series, "=Labels", "id_1")).toBe(null);
    expect(series.values.name).toBe("Labels");
    expect(setSeriesValues(ctx, series, "=Sheet1!$B$1:$B$2", "id_1")).toBe(
      null
    );
    expect(series.values.name).toBe(undefined);
  });

  it("stay when rows and columns change, and follow a renamed name", () => {
    const { ctx, live, values } = setup();
    insertRowCol(ctx, {
      type: "row",
      index: 0,
      count: 2,
      direction: "lefttop",
      id: "id_1",
    });
    deleteRowCol(ctx, { type: "column", start: 6, end: 6, id: "id_1" });
    expect(live().series[0].values).toEqual(namedChartRange("Sales"));
    expect(values()).toEqual([10, 20]);
    expect(
      saveDefinedName(
        ctx,
        { name: "Revenue", refersTo: "=Sheet1!$B$3:$B$5" },
        { name: "Sales", scope: null }
      )
    ).toBe(null);
    expect(live().series[0].values).toEqual(namedChartRange("Revenue"));
    expect(live().series[0].categories).toEqual(namedChartRange("Labels"));
    expect(values()).toEqual([10, 20, 30]);
  });

  it("show what was read last when the name is gone", () => {
    const { ctx, live, values } = setup();
    live().series[0].cache = { values: [7, 8] };
    deleteDefinedName(ctx, "Sales", null);
    expect(values()).toEqual([7, 8]);
    expect(live().series[0].values).toEqual(namedChartRange("Sales"));
  });

  it("have no cells of their own", () => {
    const { ctx, live } = setup();
    expect(getChartDataRange(live())).toBe(null);
    expect(getChartReferencedSheetIds(live(), ctx.luckysheetfile)).toEqual(
      ctx.luckysheetfile.map((sheet) => sheet.id)
    );
  });

  it("of a copied sheet are those of the copy", () => {
    const { live } = setup();
    const chart = {
      ...live(),
      titleLinks: {
        title: {
          ref: { sheetId: "id_1", row: [0, 0], column: [0, 0] },
          text: "a",
        },
      },
    };
    chart.series[0].values = namedChartRange("Own", "id_1");
    const [copy] = remapDuplicatedCharts([chart], "id_1", "id_9");
    expect(copy.series[0].values).toEqual(namedChartRange("Own", "id_9"));
    expect(copy.series[0].categories).toEqual(namedChartRange("Labels"));
    expect(copy.titleLinks.title.ref.sheetId).toBe("id_9");
  });
});
