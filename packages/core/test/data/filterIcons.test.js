import { makeContext, input } from "../formula/helpers";
import {
  applyFilterCondition,
  createFilter,
  getFilterColumnColors,
  reapplyFilter,
} from "../../src/modules/filter";
import { showsFilterButton } from "../../src/modules/filterButtons";
import { moveCellRange } from "../../src/modules/moveCells";
import { deleteRowCol, insertRowCol } from "../../src/modules/rowcol";
import { createTable } from "../../src/modules/tables";
import { setTableFilterButton } from "../../src/modules/tableFilter";

const hiddenRows = (ctx) =>
  Object.keys(ctx.config.rowhidden ?? {})
    .map(Number)
    .sort((a, b) => a - b);

/** Values, rules and rows Excel left: ConditionalFormattingSamples.xlsx. */
const SALES = [
  1781345, 534389, 1009268, 899999, 2345184, 900000, 1567090, 34678,
];
function setup() {
  const ctx = makeContext({ rows: 14, cols: 6 });
  input(ctx, "A1", "Region");
  input(ctx, "B1", "Sales");
  SALES.forEach((v, i) => {
    input(ctx, `A${i + 2}`, `r${i}`);
    input(ctx, `B${i + 2}`, `${v}`);
  });
  const cellrange = [{ row: [1, 8], column: [1, 1] }];
  ctx.luckysheetfile[0].luckysheet_conditionformat_save = [
    {
      type: "icons",
      cellrange,
      iconSet: {
        name: "3TrafficLights1",
        thresholds: [
          { type: "num", value: 0, gte: false },
          { type: "num", value: 900000, gte: false },
        ],
      },
    },
    {
      type: "default",
      cellrange,
      conditionName: "greaterThanOrEqual",
      conditionValue: ["900000"],
      stopIfTrue: true,
      format: {},
    },
  ];
  ctx.luckysheet_select_save = [
    { row: [0, 8], column: [0, 1], row_focus: 0, column_focus: 0 },
  ];
  createFilter(ctx);
  return ctx;
}
const yellow = { set: "3TrafficLights1", index: 1 };

describe("icon filters", () => {
  it("keep the rows Excel keeps", () => {
    const ctx = setup();
    applyFilterCondition(ctx, 1, { type: "icon", icons: [yellow] });
    expect(hiddenRows(ctx)).toEqual([1, 3, 5, 6, 7]);
    applyFilterCondition(ctx, 1, { type: "icon", icons: [null] });
    expect(hiddenRows(ctx)).toEqual([2, 4, 8]);
    applyFilterCondition(ctx, 1, { type: "icon", icons: [null, yellow] });
    expect(hiddenRows(ctx)).toEqual([]);
  });

  it("are applied again to changed cells", () => {
    const ctx = setup();
    applyFilterCondition(ctx, 1, { type: "icon", icons: [yellow] });
    input(ctx, "B2", "5");
    ctx.luckysheet_select_save = [
      { row: [12, 12], column: [5, 5], row_focus: 12, column_focus: 5 },
    ];
    reapplyFilter(ctx);
    expect(hiddenRows(ctx)).toEqual([3, 5, 6, 7]);
  });

  it("are offered with the icons of the column", () => {
    const ctx = setup();
    ctx.luckysheetfile[0].luckysheet_conditionformat_save.pop();
    const icons = () => getFilterColumnColors(ctx, 1, 0, 8).icons;
    expect(icons()).toEqual([
      { icon: { ...yellow, index: 2 }, checked: true, rows: [1, 3, 5, 7] },
      { icon: yellow, checked: true, rows: [2, 4, 6, 8] },
    ]);
    applyFilterCondition(ctx, 1, { type: "icon", icons: [yellow] });
    expect(icons().map((v) => v.checked)).toEqual([false, true]);
    // one look of all cells is nothing to choose from
    expect(getFilterColumnColors(ctx, 0, 0, 8).icons).toEqual([]);
  });
});

describe("columns without a filter button", () => {
  const range = (hiddenButtons) => ({
    row: [0, 8],
    column: [1, 4],
    hiddenButtons,
  });
  const sheet = (ctx) => ctx.luckysheetfile[0];
  function filtered(hiddenButtons) {
    const ctx = makeContext({ rows: 14, cols: 10 });
    sheet(ctx).filter_select = range(hiddenButtons);
    ctx.luckysheet_filter_save = sheet(ctx).filter_select;
    return ctx;
  }
  const without = (ctx) => {
    const select = sheet(ctx).filter_select;
    const out = [];
    for (let c = select.column[0]; c <= select.column[1]; c += 1)
      if (!showsFilterButton(select, c)) out.push(c);
    return out;
  };

  it("stay so when columns are inserted and deleted", () => {
    const ctx = filtered([0, 2]);
    expect(without(ctx)).toEqual([1, 3]);
    const insert = (index, direction) =>
      insertRowCol(ctx, {
        type: "column",
        index,
        count: 2,
        direction,
        id: "id_1",
      });
    insert(2, "lefttop");
    expect(without(ctx)).toEqual([1, 5]);
    insert(5, "rightbottom");
    expect(without(ctx)).toEqual([1, 5]);
    const remove = (type, start, end) =>
      deleteRowCol(ctx, { type, start, end, id: "id_1" });
    remove("column", 0, 0);
    expect(without(ctx)).toEqual([0, 4]);
    remove("row", 2, 3);
    expect(without(ctx)).toEqual([0, 4]);
    remove("column", 4, 4);
    expect(without(ctx)).toEqual([0]);
  });

  it("stay so when the filter moves with its cells", () => {
    const ctx = filtered([3]);
    moveCellRange(
      ctx,
      { sheetId: "id_1", range: { row: [0, 8], column: [1, 4] } },
      { sheetId: "id_1", row: 1, column: 3 }
    );
    expect(sheet(ctx).filter_select).toEqual({
      row: [1, 9],
      column: [3, 6],
      hiddenButtons: [3],
    });
  });

  it("of a table get one when its buttons are turned on again", () => {
    const ctx = makeContext({ rows: 14, cols: 6 });
    input(ctx, "A1", "a");
    input(ctx, "B1", "b");
    const table = () => sheet(ctx).tables[0];
    createTable(ctx, "id_1", { row: [0, 3], column: [0, 1] }, true);
    table().columns[1].hiddenButton = true;
    setTableFilterButton(ctx, table().name, false);
    expect(table().columns[1].hiddenButton).toBe(true);
    setTableFilterButton(ctx, table().name, true);
    expect(table().columns.map((col) => col.hiddenButton)).toEqual([
      undefined,
      undefined,
    ]);
  });
});
