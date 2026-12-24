import {
  adjustPageSetupForChange,
  adjustRangeForChange,
  computeSheetPageLayout,
  defaultContext,
  getPageSetup,
  parsePrintRanges,
  printRangesToText,
  setPageSetup,
  setPrintArea,
  sheetPrintGeometry,
} from "../../src";

function makeCtx(setup = {}, extra = {}) {
  const ctx = defaultContext({});
  ctx.defaultrowlen = 19;
  ctx.defaultcollen = 73;
  ctx.currentSheetId = "s1";
  const data = Array.from({ length: 200 }, () => Array(26).fill(null));
  // used: B3:D12
  data[2][1] = { v: 1, m: "1" };
  data[11][3] = { v: 2, m: "2" };
  ctx.luckysheetfile = [
    {
      name: "Data",
      id: "s1",
      order: 0,
      data,
      config: {},
      pageSetup: setup,
      ...extra,
    },
  ];
  return ctx;
}
const area = (text) => ({ printArea: parsePrintRanges(text) });
const printed = (ctx) => computeSheetPageLayout(ctx).areas.map((a) => a.range);

describe("whole columns and rows as the print area", () => {
  test("print as far as the sheet is used", () => {
    expect(printed(makeCtx(area("A:C")))).toEqual([
      { row: [0, 11], column: [0, 2] },
    ]);
    expect(printed(makeCtx(area("1:5")))).toEqual([
      { row: [0, 4], column: [0, 3] },
    ]);
    expect(computeSheetPageLayout(makeCtx(area("A:C"))).pages).toHaveLength(1);
    // a range of cells prints whole, used or not
    expect(printed(makeCtx(area("A1:C100")))).toEqual([
      { row: [0, 99], column: [0, 2] },
    ]);
  });

  test("an unused sheet prints nothing", () => {
    const ctx = makeCtx(area("A:C"));
    ctx.luckysheetfile[0].data = [[null, null, null]];
    expect(computeSheetPageLayout(ctx).pages).toEqual([]);
  });

  test("selected columns stay whole columns", () => {
    const ctx = makeCtx();
    ctx.luckysheet_select_save = [
      { row: [0, 199], column: [0, 2], column_select: true },
    ];
    setPrintArea(ctx);
    expect(printRangesToText(getPageSetup(ctx).printArea)).toBe("$A:$C");
    ctx.luckysheet_select_save = [
      { row: [3, 4], column: [0, 25], row_select: true },
    ];
    setPrintArea(ctx);
    expect(printRangesToText(getPageSetup(ctx).printArea)).toBe("$4:$5");
  });

  test("they stay whole when rows are inserted or deleted", () => {
    const ctx = makeCtx(area("A:C,2:3"));
    const run = (change) =>
      adjustPageSetupForChange(ctx, change, {
        adjustRange: (r, id) => adjustRangeForChange(r, change, id),
      });
    const at = { sheetId: "s1", axis: "row" };
    run({ type: "delete", start: 5, end: 9, ...at });
    run({ type: "insert", index: 0, count: 2, ...at });
    expect(printRangesToText(getPageSetup(ctx).printArea)).toBe("$A:$C,$4:$5");
  });
});

test("a sheet with very many own row heights has a geometry", () => {
  const rowlen = {};
  for (let r = 0; r < 300000; r += 1) rowlen[r] = 30;
  const ctx = makeCtx({}, { config: { rowlen } });
  expect(sheetPrintGeometry(ctx, ctx.luckysheetfile[0]).rowCount).toBe(300000);
});

test("a read-only workbook keeps its page setup", () => {
  const ctx = makeCtx({ scale: 50 });
  ctx.allowEdit = false;
  setPageSetup(ctx, { scale: 80 });
  expect(getPageSetup(ctx)).toEqual({ scale: 50 });
});
