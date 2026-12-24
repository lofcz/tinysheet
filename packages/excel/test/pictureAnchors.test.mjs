// Floating pictures keep how they follow their cells.
import test from "node:test";
import assert from "node:assert/strict";
import { exportToXlsx } from "../dist/index.js";
import { importXlsx, zipText } from "./helpers.mjs";

const PNG =
  "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";

test("the anchors of pictures survive a round trip", async () => {
  const box = { left: 84, top: 45, width: 100, height: 40 };
  const at = (row, col, rowOff, colOff) => ({ row, col, rowOff, colOff });
  const images = [
    { id: "a", src: PNG, ...box },
    { id: "b", src: PNG, ...box, type: "1" },
    { id: "c", src: PNG, ...box, type: "3" },
    // moved by resized rows since its box was stored: the anchor counts
    {
      id: "d",
      src: PNG,
      ...box,
      anchor: { from: at(5, 1, 5, 10), to: at(7, 2, 5, 36), box },
    },
    // stored anew without its anchor: the box counts
    {
      id: "e",
      src: PNG,
      ...box,
      anchor: {
        from: at(5, 1, 5, 10),
        to: at(7, 2, 5, 36),
        box: { ...box, left: 0 },
      },
    },
  ];
  const bytes = await exportToXlsx([
    { name: "S", id: "s", order: 0, status: 1, celldata: [], images },
  ]);
  const xml = await zipText(bytes, "xl/drawings/drawing1.xml");
  assert.deepEqual(
    [...xml.matchAll(/<xdr:(\w+Anchor)(?: editAs="(\w+)")?>/g)].map((m) => [
      m[1],
      m[2],
    ]),
    [
      ["oneCellAnchor", undefined],
      ["twoCellAnchor", "twoCell"],
      ["twoCellAnchor", "absolute"],
      ["oneCellAnchor", undefined],
      ["oneCellAnchor", undefined],
    ]
  );
  const back = (await importXlsx(bytes)).sheets[0].images;
  assert.deepEqual(
    back.map(({ type }) => type),
    ["2", "1", "3", "2", "2"]
  );
  const corners = (tag) =>
    [...xml.matchAll(new RegExp(`<xdr:${tag}>(.*?)</xdr:${tag}>`, "gs"))].map(
      (m) =>
        ["row", "col", "rowOff", "colOff"].map((name) => {
          const value = Number(
            new RegExp(`<xdr:${name}>(\\d+)<`).exec(m[1])[1]
          );
          return name.endsWith("Off") ? value / 9525 : value;
        })
    );
  const start = [2, 1, 5, 10];
  const end = [4, 2, 5, 36];
  assert.deepEqual(corners("from"), [
    start,
    start,
    start,
    [5, 1, 5, 10],
    start,
  ]);
  assert.deepEqual(corners("to"), [end, end]);
});
