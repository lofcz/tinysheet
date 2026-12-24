import { makeContext } from "../formula/helpers";
import {
  deleteChart,
  deleteObjects,
  getShapeBox,
  groupObjects,
  insertChart,
  insertShape,
  moveChartToNewSheet,
  moveObjects,
  objectsReadOnly,
  pasteChart,
  rotateObjects,
  selectObjects,
  setShapePlacement,
  ungroupObjects,
} from "../../src";
import { insertRowCol } from "../../src/modules/rowcol";
import { adjustShapesForChange } from "../../src/modules/shapes";

const ROW = 20;
const COL = 74;
const shape = (ctx, left, top, width = 40, height = 20, key = "rect") =>
  insertShape(ctx, key, { box: { left, top, width, height } }).id;
const sheet = (ctx) => ctx.luckysheetfile[0];
const byId = (ctx, id) => sheet(ctx).shapes.find((s) => s.id === id);
const boxOf = (ctx, id) => getShapeBox(ctx, byId(ctx, id));
const refs = (...ids) =>
  ids.map((id) => ({ kind: id.startsWith("chart") ? "chart" : "shape", id }));
const context = () => makeContext({ rows: 60, cols: 20 });

const mixed = () => {
  const ctx = context();
  const a = shape(ctx, 10, 10);
  const b = shape(ctx, 100, 10);
  insertChart(ctx, { type: "column" });
  const c = sheet(ctx).charts[0].id;
  const pick = (list) =>
    selectObjects(
      ctx,
      list.map((id) => ({ kind: id === c ? "chart" : "shape", id })),
      true
    );
  return { ctx, a, b, c, pick };
};

test("a group of a chart and a shape ends when one of them goes", () => {
  const { ctx, a, b, c, pick } = mixed();
  pick([a, c]);
  expect(groupObjects(ctx)).toBeTruthy();
  const { group } = byId(ctx, a);
  expect(sheet(ctx).charts[0].group).toBe(group);
  // a copy of the chart is not in it
  pasteChart(ctx, sheet(ctx).charts[0]);
  expect(sheet(ctx).charts.map((x) => x.group)).toEqual([group, undefined]);
  deleteChart(ctx, c);
  expect(byId(ctx, a).group).toBeUndefined();
  expect(byId(ctx, b)).toBeTruthy();
});

test("deleteObjects takes charts and shapes", () => {
  const { ctx, a, b, c, pick } = mixed();
  pick([a, c]);
  deleteObjects(ctx, [
    { kind: "shape", id: a },
    { kind: "chart", id: c },
  ]);
  expect(sheet(ctx).charts).toEqual([]);
  expect(sheet(ctx).shapes.map((s) => s.id)).toEqual([b]);
  expect(ctx.activeChart).toBeUndefined();
});

test("a group turns and flips as a whole", () => {
  const ctx = context();
  const a = shape(ctx, 100, 100, 40, 20);
  const b = shape(ctx, 200, 100, 40, 20);
  selectObjects(ctx, refs(a, b), true);
  groupObjects(ctx);
  rotateObjects(ctx, "right");
  // about the centre (170, 110): beside each other becomes above each other
  expect(boxOf(ctx, a)).toMatchObject({ left: 150, top: 50 });
  expect(boxOf(ctx, b)).toMatchObject({ left: 150, top: 150 });
  expect(byId(ctx, a).rot).toBe(90);
  rotateObjects(ctx, "left");
  expect(boxOf(ctx, a)).toMatchObject({ left: 100, top: 100 });
  expect(byId(ctx, a).rot).toBeUndefined();
  rotateObjects(ctx, "flipH");
  expect(boxOf(ctx, a)).toMatchObject({ left: 200, top: 100 });
  expect(byId(ctx, a).flipH).toBe(true);
});

test("a flipped shape leans the other way", () => {
  const ctx = context();
  const a = shape(ctx, 100, 100);
  byId(ctx, a).rot = 30;
  selectObjects(ctx, refs(a), true);
  rotateObjects(ctx, "flipV");
  expect(byId(ctx, a)).toMatchObject({ rot: 330, flipV: true });
});

test("rows inserted right behind a shape do not stretch it", () => {
  const ctx = context();
  // two whole rows, and a level line on the edge of a row
  const a = shape(ctx, 0, ROW, COL, 2 * ROW);
  const line = shape(ctx, 0, 3 * ROW, 50, 0, "line");
  insertRowCol(ctx, {
    type: "row",
    index: 3,
    count: 2,
    direction: "lefttop",
    id: sheet(ctx).id,
  });
  expect(boxOf(ctx, a)).toMatchObject({ top: ROW, height: 2 * ROW });
  expect(boxOf(ctx, line)).toMatchObject({ top: 5 * ROW, height: 0 });
});

test("a shape does what its properties say when rows are inserted", () => {
  const ctx = context();
  const ids = [0, 1, 2].map((i) => shape(ctx, i * 100, ROW + 5, 40, 3 * ROW));
  setShapePlacement(ctx, [ids[1]], "oneCell");
  setShapePlacement(ctx, [ids[2]], "absolute");
  const insert = (index) =>
    insertRowCol(ctx, {
      type: "row",
      index,
      count: 1,
      direction: "lefttop",
      id: sheet(ctx).id,
    });
  insert(2);
  const [sizes, moves, stays] = ids.map((id) => boxOf(ctx, id));
  expect(sizes).toMatchObject({ top: ROW + 5, height: 4 * ROW });
  expect(moves).toMatchObject({ top: ROW + 5, height: 3 * ROW });
  expect(stays).toMatchObject({ top: ROW + 5, height: 3 * ROW });
  insert(0);
  expect(ids.map((id) => boxOf(ctx, id).top)).toEqual([
    2 * ROW + 5,
    2 * ROW + 5,
    ROW + 5,
  ]);
  setShapePlacement(ctx, [ids[2]], undefined);
  expect(byId(ctx, ids[2]).box).toBeUndefined();
  expect(boxOf(ctx, ids[2])).toMatchObject({ top: ROW + 5, height: 3 * ROW });
});

test("moved cells take the shapes on them along", () => {
  const ctx = context();
  const { id } = sheet(ctx);
  const on = shape(ctx, COL + 4, ROW + 4, 40, 10);
  const partly = shape(ctx, COL + 4, ROW + 4, 3 * COL, 10);
  adjustShapesForChange(ctx, {
    type: "move",
    sheetId: id,
    range: { row: [1, 2], column: [1, 2] },
    toSheetId: id,
    toRow: 11,
    toColumn: 4,
  });
  expect(boxOf(ctx, on)).toMatchObject({
    left: 4 * COL + 4,
    top: 11 * ROW + 4,
  });
  expect(boxOf(ctx, partly)).toMatchObject({ left: COL + 4, top: ROW + 4 });
});

test("a protected sheet keeps its objects as they are", () => {
  const { ctx, a, b, c, pick } = mixed();
  const before = JSON.stringify([sheet(ctx).shapes, sheet(ctx).charts]);
  expect(objectsReadOnly(ctx)).toBe(false);
  sheet(ctx).config = { ...sheet(ctx).config, authority: { sheet: 1 } };
  ctx.config = sheet(ctx).config;
  expect(objectsReadOnly(ctx)).toBe(true);
  pick([a, b]);
  groupObjects(ctx);
  ungroupObjects(ctx);
  rotateObjects(ctx, "right");
  moveObjects(ctx, [{ kind: "shape", id: a }], 10, 10);
  deleteObjects(ctx, [{ kind: "shape", id: a }]);
  expect(insertShape(ctx, "rect", {})).toBeNull();
  const sheets = ctx.luckysheetfile.length;
  expect(moveChartToNewSheet(ctx, undefined, c, "Chart1")).toBeNull();
  expect(ctx.luckysheetfile).toHaveLength(sheets);
  expect(JSON.stringify([sheet(ctx).shapes, sheet(ctx).charts])).toBe(before);
});
