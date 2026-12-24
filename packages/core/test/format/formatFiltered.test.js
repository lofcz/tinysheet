import { contextFactory } from "../factories/context";
import { getFlowdata } from "../../src/context";
import { getBorderInfoComputeRange } from "../../src/modules/border";
import {
  applyCellStyle,
  applyFormatCells,
} from "../../src/modules/formatCells";

/** Five rows; a filter hides rows 1 and 2, row 3 is hidden by hand. */
const filtered = () => {
  const rowhidden = { 1: 0, 2: 0 };
  const config = { rowhidden: { ...rowhidden, 3: 0 } };
  return contextFactory({
    luckysheet_select_save: [
      { row: [0, 4], column: [0, 0], row_focus: 0, column_focus: 0 },
    ],
    config,
    filter: { 0: { rowhidden } },
    luckysheetfile: [
      {
        id: "id_1",
        name: "Sheet1",
        data: Array.from({ length: 5 }, (_, r) => [{ v: r, m: `${r}`, fs: 9 }]),
        config,
        filter: { 0: { rowhidden } },
      },
    ],
  });
};
const column = (ctx, key) => getFlowdata(ctx).map((row) => row[0][key]);
const line = { style: "1", color: "#ff0000" };

describe("formatting a filtered selection", () => {
  test("rows the filter hides keep their formats", () => {
    const ctx = filtered();
    applyFormatCells(ctx, { bg: "#ffff00" });
    expect(column(ctx, "bg")).toEqual([
      "#ffff00",
      undefined,
      undefined,
      "#ffff00",
      "#ffff00",
    ]);
  });

  test("the Normal style too", () => {
    const ctx = filtered();
    applyCellStyle(ctx, "normal");
    expect(column(ctx, "fs")).toEqual([undefined, 9, 9, undefined, undefined]);
  });

  test("borders go around and between the visible rows", () => {
    const ctx = filtered();
    applyFormatCells(ctx, {
      borders: { top: line, bottom: line, insideH: line },
    });
    // all rows shown again
    ctx.config.rowhidden = {};
    const b = getBorderInfoComputeRange(ctx, 0, 4, 0, 0);
    expect(b["0_0"]).toMatchObject({ t: line, b: line });
    expect(b["4_0"]).toMatchObject({ t: line, b: line });
    expect(b["2_0"]?.t ?? null).toBeNull();
    expect(b["1_0"]?.b ?? null).toBeNull();
  });

  test("an outline has no line at the gap", () => {
    const ctx = filtered();
    applyFormatCells(ctx, { borders: { top: line, bottom: line } });
    // all rows shown again
    ctx.config.rowhidden = {};
    const b = getBorderInfoComputeRange(ctx, 0, 4, 0, 0);
    expect(b["0_0"].t).toEqual(line);
    expect(b["0_0"].b ?? null).toBeNull();
    expect(b["3_0"]?.t ?? null).toBeNull();
    expect(b["4_0"].b).toEqual(line);
  });
});
