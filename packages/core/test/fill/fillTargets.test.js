import { contextFactory } from "../factories/context";
import { api } from "../../src";
import {
  createDropCellRange,
  dropCellCache,
  fillSelectionFromEdge,
  onDropCellSelectEnd,
} from "../../src/modules/dropCell";
import { getFlowdata } from "../../src/context";
import { groupValuesRefresh } from "../../src/modules/formula";

const grid = (rows, cols) =>
  Array.from({ length: rows }, () => Array(cols).fill(null));
const num = (v) => ({ v, m: String(v), ct: { fa: "General", t: "n" } });
const text = (v) => ({ v, m: v, ct: { fa: "General", t: "g" } });

function makeCtx(data, { sheet, select, ...extra } = {}) {
  const config = extra.config ?? {};
  return contextFactory({
    luckysheetfile: [
      { id: "id_1", name: "Sheet1", order: 0, data, config, ...sheet },
    ],
    visibledatarow: data.map((_, i) => (i + 1) * 20),
    visibledatacolumn: data[0].map((_, i) => (i + 1) * 74),
    luckysheetCellUpdate: [],
    getRefs: () => ({ globalCache: { undoList: [], redoList: [] } }),
    ...extra,
    config,
    luckysheet_select_save: [
      {
        ...(select ?? { row: [0, 0], column: [0, 0] }),
        row_focus: select?.row[0] ?? 0,
        column_focus: select?.column[0] ?? 0,
      },
    ],
  });
}

const col = (ctx, c, from, to) =>
  getFlowdata(ctx)
    .slice(from, to + 1)
    .map((row) => row[c]?.v ?? null);

const down = (ctx, row, column) => {
  ctx.luckysheet_select_save = [
    { row, column, row_focus: row[0], column_focus: column[0] },
  ];
  fillSelectionFromEdge(ctx, "down");
};

describe("the fill handle's gesture", () => {
  const container = document.createElement("div");
  container.className = "fortune-cell-area";
  container.getBoundingClientRect = () => ({
    left: 0,
    top: 0,
    right: 440,
    bottom: 200,
    width: 440,
    height: 200,
  });
  const at = (clientX, clientY) => ({ clientX, clientY, button: 0 });
  const setup = (extra = {}) => {
    const data = grid(8, 5);
    data[0][0] = num(1);
    data[0][1] = text("right");
    const ctx = makeCtx(data, extra);
    Object.assign(ctx.luckysheet_select_save[0], {
      left: 0,
      top: 0,
      width: 73,
      height: 19,
      left_move: 0,
      top_move: 0,
      width_move: 73,
      height_move: 19,
    });
    return ctx;
  };
  const drag = (ctx, from, to) => {
    createDropCellRange(ctx, from, container);
    onDropCellSelectEnd(ctx, to, container);
  };
  const selected = (ctx) =>
    ctx.luckysheet_select_save.map((s) => [...s.row, ...s.column]);

  // the handle reaches past the corner of the cell
  test.each([
    [72, 18],
    [77, 18],
    [72, 23],
    [77, 23],
  ])("a click at %i, %i fills nothing", (x, y) => {
    const ctx = setup();
    drag(ctx, at(x, y), at(x, y));
    expect(getFlowdata(ctx)[0][1].v).toBe("right");
    expect(getFlowdata(ctx)[1][0]).toBe(null);
    expect(selected(ctx)).toEqual([[0, 0, 0, 0]]);
  });

  test.each([
    [72, 18],
    [77, 23],
  ])("a drag from %i, %i follows the corner of the selection", (x, y) => {
    const ctx = setup();
    drag(ctx, at(x, y), at(x, y + 12));
    expect(col(ctx, 0, 0, 2)).toEqual([1, 1, null]);
    expect(selected(ctx)).toEqual([[0, 1, 0, 0]]);

    const other = setup();
    drag(other, at(x, y), at(x + 40, y + 2));
    expect(getFlowdata(other)[0][1].v).toBe(1);
    expect(selected(other)).toEqual([[0, 0, 0, 1]]);
  });

  test("dragged beside a tall selection it fills to the side", () => {
    const ctx = setup({ select: { row: [0, 3], column: [0, 0] } });
    Object.assign(ctx.luckysheet_select_save[0], { height_move: 79 });
    drag(ctx, at(72, 78), at(110, 10));
    expect(getFlowdata(ctx)[0][1].v).toBe(1);
    expect(selected(ctx)).toEqual([[0, 3, 0, 1]]);
  });

  test("a refused fill leaves the selection as it was", () => {
    const ctx = setup({ config: { rowReadOnly: { 2: 1 } } });
    drag(ctx, at(72, 18), at(72, 70));
    expect(col(ctx, 0, 0, 3)).toEqual([1, null, null, null]);
    expect(selected(ctx)).toEqual([[0, 0, 0, 0]]);
  });

  test("a read-only workbook fills nothing", () => {
    const ctx = setup({ allowEdit: false });
    createDropCellRange(ctx, at(72, 18), container);
    expect(ctx.luckysheet_cell_selected_extend).toBeFalsy();
  });
});

describe("what a fill writes", () => {
  test.each([
    [
      "a table",
      {
        tables: [
          {
            name: "T",
            headerRow: true,
            range: { row: [0, 4], column: [0, 0] },
            filters: { 0: { rowhidden: { 2: 0, 3: 0 } } },
          },
        ],
      },
    ],
    ["the advanced filter", { advancedFilter: { hidden: [2, 3] } }],
  ])("rows hidden by %s stay as they are", (_name, sheet) => {
    const data = grid(5, 1);
    ["Head", 7, "x", "y", 9].forEach((v, i) => {
      data[i][0] = text(v);
    });
    const ctx = makeCtx(data, {
      config: { rowhidden: { 2: 0, 3: 0 } },
      sheet,
    });
    down(ctx, [1, 4], [0, 0]);
    expect(col(ctx, 0, 1, 4)).toEqual([7, "x", "y", 7]);
  });

  test("a formula keeps its number format over a text or an error", () => {
    const data = grid(3, 3);
    data[0][0] = num(10);
    const kc = '#,##0.00 "Kč"';
    data[0][1] = {
      f: '=IF(A1="","",A1)',
      v: 10,
      m: "10.00 Kč",
      ct: { fa: kc, t: "n" },
    };
    data[0][2] = { f: "=1/A1", v: 0.1, m: "10%", ct: { fa: "0%", t: "n" } };
    const ctx = makeCtx(data);
    down(ctx, [0, 2], [1, 2]);
    const d = getFlowdata(ctx);
    expect(d[1][1].ct.fa).toBe(kc);
    expect(d[1][2]).toMatchObject({ v: "#DIV/0!", ct: { fa: "0%" } });

    api.setCellValue(ctx, 1, 0, 5, null);
    down(ctx, [0, 1], [1, 2]);
    groupValuesRefresh(ctx);
    expect([d[1][1].m, d[1][2].m]).toEqual(["5.00 Kč", "20%"]);
  });

  test("a date formula stays a date", () => {
    const data = grid(3, 2);
    data[0][0] = num(45000);
    data[1][0] = num(45001);
    data[0][1] = {
      f: "=A1+1",
      v: 45001,
      m: "2023-03-16",
      ct: { fa: "yyyy-mm-dd", t: "d" },
    };
    const ctx = makeCtx(data);
    down(ctx, [0, 1], [1, 1]);
    expect(getFlowdata(ctx)[1][1]).toMatchObject({
      v: 45002,
      m: "2023-03-17",
    });
  });

  test("hyperlinks go with their cells", () => {
    const link = (linkAddress) => ({ linkType: "webpage", linkAddress });
    const data = grid(3, 2);
    data[0][0] = { ...text("a"), hl: { r: 0, c: 0, id: "id_1" } };
    data[0][1] = text("plain");
    data[2][1] = { ...text("old"), hl: { r: 2, c: 1, id: "id_1" } };
    const ctx = makeCtx(data, {
      sheet: { hyperlink: { "0_0": link("a.cz"), "2_1": link("old.cz") } },
    });
    down(ctx, [0, 2], [0, 1]);
    expect(ctx.luckysheetfile[0].hyperlink).toEqual({
      "0_0": link("a.cz"),
      "1_0": link("a.cz"),
      "2_0": link("a.cz"),
    });
    const d = getFlowdata(ctx);
    expect(d[2][0].hl).toEqual({ r: 2, c: 0, id: "id_1" });
    expect(d[2][1].hl).toBeUndefined();
  });

  test("notes stay with their cells", () => {
    const note = (value) => ({ value, isShow: false });
    const data = grid(3, 1);
    data[0][0] = { ...num(1), ps: note("source") };
    data[1][0] = { ...num(2), ps: note("target") };
    const ctx = makeCtx(data);
    down(ctx, [0, 2], [0, 0]);
    expect(getFlowdata(ctx).map((row) => [row[0].v, row[0].ps?.value])).toEqual(
      [
        [1, "source"],
        [1, "target"],
        [1, undefined],
      ]
    );
  });

  describe("conditional formats", () => {
    const area = (r1, r2, c1, c2) => ({ row: [r1, r2], column: [c1, c2] });
    const setup = (...cellranges) => {
      const data = grid(12, 3);
      data[0] = [num(1), num(2), num(3)];
      return makeCtx(data, {
        sheet: {
          luckysheet_conditionformat_save: cellranges.map((cellrange) => ({
            type: "default",
            cellrange,
          })),
        },
      });
    };
    const covered = (ctx, i = 0) => {
      const cells = [];
      ctx.luckysheetfile[0].luckysheet_conditionformat_save[
        i
      ]?.cellrange.forEach(({ row, column }) => {
        for (let r = row[0]; r <= row[1]; r += 1)
          for (let c = column[0]; c <= column[1]; c += 1)
            cells.push(`${r}_${c}`);
      });
      return cells.sort();
    };

    test("fill the columns they format", () => {
      const ctx = setup([area(0, 0, 0, 0)]);
      down(ctx, [0, 3], [0, 1]);
      expect(covered(ctx)).toEqual(["0_0", "1_0", "2_0", "3_0"]);
    });

    test("do not grow when the target has them", () => {
      const ctx = setup([area(0, 9, 0, 0)]);
      down(ctx, [0, 3], [0, 0]);
      down(ctx, [0, 3], [0, 0]);
      expect(
        ctx.luckysheetfile[0].luckysheet_conditionformat_save[0].cellrange
      ).toEqual([area(0, 9, 0, 0)]);
    });

    test("replace those of the target", () => {
      const ctx = setup([area(0, 0, 0, 0)], [area(2, 5, 0, 0)]);
      down(ctx, [0, 3], [0, 0]);
      expect(covered(ctx, 0)).toEqual(["0_0", "1_0", "2_0", "3_0"]);
      expect(covered(ctx, 1)).toEqual(["4_0", "5_0"]);
    });

    test("repeat with the pattern of the source", () => {
      const ctx = setup([area(1, 1, 0, 0)]);
      ctx.luckysheet_select_save = [area(0, 1, 0, 0)];
      api.autoFillCell(ctx, area(0, 1, 0, 0), area(2, 6, 0, 0), "down");
      expect(covered(ctx)).toEqual(["1_0", "3_0", "5_0"]);
      const up = setup([area(8, 8, 0, 0)]);
      api.autoFillCell(up, area(7, 8, 0, 0), area(2, 6, 0, 0), "up");
      expect(covered(up)).toEqual(["2_0", "4_0", "6_0", "8_0"]);
    });
  });
});

describe("autoFillCell", () => {
  const setup = (extra) => {
    const data = grid(9, 6);
    data[0][0] = num(1);
    data[1][0] = num(2);
    data[0][2] = { f: "=SUM(A3:A5)", v: 0, m: "0" };
    return makeCtx(data, {
      select: { row: [8, 8], column: [5, 5] },
      sheet: { calcChain: [{ r: 0, c: 2, id: "id_1" }] },
      ...extra,
    });
  };
  const fill = (ctx) =>
    api.autoFillCell(
      ctx,
      { row: [0, 1], column: [0, 0] },
      { row: [2, 4], column: [0, 0] },
      "down"
    );

  test("recalculates what reads the filled cells", () => {
    const ctx = setup();
    fill(ctx);
    groupValuesRefresh(ctx);
    expect(getFlowdata(ctx)[0][2].v).toBe(12);
  });

  test("does not depend on the last drag or the selection", () => {
    dropCellCache.ctrlKey = true;
    const ctx = setup({ config: { rowReadOnly: { 8: 1 } } });
    fill(ctx);
    expect(col(ctx, 0, 0, 4)).toEqual([1, 2, 3, 4, 5]);
  });

  test.each([
    ["the source", { r: 0, c: 0, rs: 1, cs: 2 }],
    ["the cells to fill", { r: 3, c: 0, rs: 2, cs: 1 }],
  ])("leaves merged cells in %s whole", (_what, merge) => {
    const ctx = setup({
      config: { merge: { [`${merge.r}_${merge.c}`]: merge } },
    });
    const data = getFlowdata(ctx);
    for (let r = merge.r; r < merge.r + merge.rs; r += 1) {
      for (let c = merge.c; c < merge.c + merge.cs; c += 1) {
        const mc = { r: merge.r, c: merge.c };
        data[r][c] = { ...data[r][c], mc };
      }
    }
    data[merge.r][merge.c].mc = merge;
    const before = JSON.stringify(data);
    fill(ctx);
    expect(JSON.stringify(getFlowdata(ctx))).toBe(before);
  });
});
