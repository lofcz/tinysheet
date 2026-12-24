import { cellAt, makeHost, type } from "../editing/historyHarness";
import { handleMerge } from "../../src/modules/toolbar";

test("a formula that moves to the first merged cell is calculated there", () => {
  const host = makeHost();
  type(host, "C3", "=ROW()*2");
  type(host, "E1", "=B2");
  host.select("B2", "C3");
  host.act((d) => handleMerge(d, "merge-all"));
  expect(cellAt(host.ctx, "B2")).toMatchObject({ f: "=ROW()*2", v: 4, m: "4" });
  expect(cellAt(host.ctx, "E1").v).toBe(4);
});
