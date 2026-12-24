import { cellAt, makeHost, type, val } from "../editing/historyHarness";
import { flashFill } from "../../src/modules/flashFill";
import { mergeCells } from "../../src/modules/merge";

test("Flash Fill leaves pictures and what merged cells cover alone", () => {
  const host = makeHost();
  ["Ann Lee", "Bob Ray", "Cid Fox", "Dan Poe", "Eva Orr"].forEach((name, i) =>
    type(host, `A${i + 1}`, name)
  );
  type(host, "B1", "Ann");
  const img = { src: "data:image/png;base64,AA==" };
  host.act((ctx) => {
    ctx.luckysheetfile[0].data[4][1] = { img };
    mergeCells(ctx, "id_1", [{ row: [1, 2], column: [1, 1] }], "merge-all");
    ctx.config = ctx.luckysheetfile[0].config;
  });
  host.select("B1");
  host.act((ctx) => {
    flashFill(ctx);
  });
  expect(val(host.ctx, "B2")).toBe("Bob");
  expect(cellAt(host.ctx, "B3")).toEqual({ mc: { r: 1, c: 1 } });
  expect(val(host.ctx, "B4")).toBe("Dan");
  expect(cellAt(host.ctx, "B5")).toEqual({ img });
});
