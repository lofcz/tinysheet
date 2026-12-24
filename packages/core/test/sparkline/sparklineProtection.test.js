import { makeContext, input } from "../formula/helpers";
import {
  clearSparklineGroups,
  clearSparklines,
  editSparklineData,
  editSparklineGroup,
  groupSparklines,
  insertSparklines,
  setSparklineGroupOptions,
  ungroupSparklines,
} from "../../src/modules/sparkline";

const ID = "id_1";
const cells = [{ row: [0, 1], column: [3, 3] }];

function setup() {
  const ctx = makeContext();
  input(ctx, "A1", "1");
  input(ctx, "B1", "2");
  insertSparklines(ctx, { type: "line", data: "A1:B2", location: "D1:D2" });
  return ctx;
}

const changes = {
  insert: (ctx) =>
    insertSparklines(ctx, { type: "column", data: "A1:B1", location: "E1" }),
  "edit group": (ctx, id) => editSparklineGroup(ctx, ID, id, "A1:B2", "F1:F2"),
  "edit data": (ctx) => editSparklineData(ctx, ID, 0, 3, "A1:A2"),
  options: (ctx, id) => setSparklineGroupOptions(ctx, ID, [id], { high: true }),
  group: (ctx) => groupSparklines(ctx, ID, cells),
  ungroup: (ctx) => ungroupSparklines(ctx, ID, cells),
  clear: (ctx) => clearSparklines(ctx, ID, cells),
  "clear groups": (ctx) => clearSparklineGroups(ctx, ID, cells),
};

describe.each(Object.entries(changes))("%s", (_name, change) => {
  test.each([
    [
      "a protected sheet",
      (ctx) => {
        const config = { authority: { sheet: 1 } };
        ctx.luckysheetfile[0].config = config;
        ctx.config = config;
      },
    ],
    [
      "a read-only workbook",
      (ctx) => {
        ctx.allowEdit = false;
      },
    ],
  ])("changes nothing on %s", (_where, lock) => {
    const ctx = setup();
    lock(ctx);
    const before = JSON.stringify(ctx.luckysheetfile[0].sparklineGroups);
    change(ctx, ctx.luckysheetfile[0].sparklineGroups[0].id);
    expect(JSON.stringify(ctx.luckysheetfile[0].sparklineGroups)).toBe(before);
    expect(!!ctx.protectionAlert).toBe(ctx.allowEdit !== false);
  });
});
