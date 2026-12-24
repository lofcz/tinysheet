import test from "node:test";
import assert from "node:assert/strict";
import { exportToXlsx } from "../dist/index.js";
import { zipText } from "./helpers.mjs";

const SHEET1 = "xl/worksheets/sheet1.xml";

const cell = (r, c, v, extra = {}) => ({
  r,
  c,
  v: { v, m: String(v), ct: { fa: "General", t: "g" }, ...extra },
});

const sheet = (extra = {}) => ({
  name: "S",
  celldata: [cell(0, 0, "x")],
  config: {},
  ...extra,
});

const outline = (row, column, extra = {}) => ({
  rangeType: "range",
  borderType: "border-outside",
  style: "1",
  color: "#000000",
  range: [{ row, column }],
  ...extra,
});

test("borders around empty cells are exported", async () => {
  const xml = await zipText(
    await exportToXlsx([
      sheet({
        celldata: [cell(2, 0, "x")],
        config: { borderInfo: [outline([4, 5], [1, 2])] },
      }),
    ]),
    SHEET1
  );
  const styled = [...xml.matchAll(/<c r="([A-Z]+\d+)" s="\d+"/g)];
  assert.deepEqual(
    styled.map((m) => m[1]),
    ["B5", "C5", "B6", "C6"]
  );
});

test("borders of a whole column end with the sheet", async () => {
  const data = Array.from({ length: 3 }, () => [null, null]);
  const xml = await zipText(
    await exportToXlsx([
      sheet({
        celldata: undefined,
        data,
        row: 3,
        column: 2,
        config: { borderInfo: [outline([0, 1048575], [0, 0])] },
      }),
    ]),
    SHEET1
  );
  assert.equal(xml.match(/<row /g).length, 3);
});

test("damaged border entries and stale merges do not stop an export", async () => {
  const xml = await zipText(
    await exportToXlsx([
      sheet({
        celldata: [cell(0, 0, "x", { mc: { r: 0, c: 0, rs: 2, cs: 2 } })],
        config: {
          borderInfo: [
            outline([0, 1], [0, 1], { borderType: "border-all" }),
            outline([3, 3], [0, 0], { color: undefined }),
            { rangeType: "range", borderType: "border-all" },
            { rangeType: "cell" },
            {
              rangeType: "cell",
              value: { row_index: 5, col_index: 0, l: { style: 99 } },
            },
          ],
        },
      }),
    ]),
    "xl/styles.xml"
  );
  assert.match(xml, /<left style="thin"><color rgb="FF000000"\/>/);
});

test("diagonal borders are exported", async () => {
  const slash = (row_focus, column_focus) => ({
    rangeType: "range",
    borderType: "border-slash",
    style: "8",
    color: "#FF0000",
    range: [
      {
        row: [row_focus, 4],
        column: [column_focus, 4],
        row_focus,
        column_focus,
      },
    ],
  });
  const bytes = await exportToXlsx([
    sheet({
      celldata: [cell(0, 0, "x")],
      row: 10,
      column: 10,
      config: {
        merge: { "3_3": { r: 3, c: 3, rs: 2, cs: 2 } },
        borderInfo: [
          slash(1, 1),
          slash(3, 3),
          {
            rangeType: "cell",
            value: {
              row_index: 6,
              col_index: 0,
              u: { style: 1, color: "#0000FF" },
            },
          },
        ],
      },
    }),
  ]);
  const xml = await zipText(bytes, SHEET1);
  const styles = await zipText(bytes, "xl/styles.xml");
  const borders = [
    ...styles.matchAll(/<border\b[^>]*?(?:\/>|>.*?<\/border>)/gs),
  ].map((m) => m[0]);
  const formats = [
    .../<cellXfs.*<\/cellXfs>/s
      .exec(styles)[0]
      .matchAll(/<xf\b[^>]*borderId="(\d+)"/g),
  ].map((m) => borders[Number(m[1])]);
  const borderOf = (ref) =>
    formats[Number(new RegExp(`<c r="${ref}" s="(\\d+)"`).exec(xml)[1])];
  const down =
    /^<border diagonalDown="1">.*<diagonal style="medium"><color rgb="FFFF0000"\/>/;
  assert.match(borderOf("B2"), down);
  assert.match(borderOf("D4"), down);
  assert.match(
    borderOf("A7"),
    /^<border diagonalUp="1">.*<diagonal style="thin"><color rgb="FF0000FF"\/>/
  );
});
