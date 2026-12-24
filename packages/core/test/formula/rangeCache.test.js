import {
  makeSheet,
  makeCtx,
  putFormula,
  putValue,
  edit,
  val,
} from "./recalc-helpers";
import { evaluateFormulaText } from "../../src/modules/evaluateFormula";
import { recalcAfterStructuralChange } from "../../src/modules/refAdjust";
import { groupValuesRefresh } from "../../src";
import { RangeCache } from "../../src/modules/rangeCache";

let seed = 11;
const random = (n) => {
  seed = (seed * 1103515245 + 12345) % 2147483648;
  return Math.floor((seed / 2147483648) * n);
};

describe("ranges kept during a recalculation", () => {
  test("every result is what the formula gives on its own", () => {
    const rows = 520;
    const a = () => random(rows) + 1;
    const range = (col) => {
      const [x, y] = [a(), a()].sort((p, q) => p - q);
      return [
        `${col}:${col}`,
        `${col}$1:${col}${y}`,
        `${col}${x}:${col}${y}`,
        `A${x}:${col}${y}`,
        `Other!${col}$1:${col}${y}`,
      ][random(5)];
    };
    const make = (r, cols) => {
      const col = () => cols[random(cols.length)];
      return [
        () => `=SUM(${range(col())})`,
        () => `=AVERAGE(${range(col())})`,
        () => `=MAX(${range(col())})-MIN(${range(col())})`,
        () => `=COUNT(${range(col())})+COUNTA(${range(col())})`,
        () => `=COUNTIF(${range(col())},A${r + 1})`,
        () => `=SUMIF(A$1:A$${rows},A${r + 1},B$1:B$${rows})`,
        () => `=IFERROR(MATCH(A${r + 1},${range("A")},0),-1)`,
        () => `=A${r + 1}*2+Other!B${r + 1}`,
      ][random(8)]();
    };
    for (let round = 0; round < 3; round += 1) {
      const s1 = makeSheet("Main", "s1", rows, 6);
      const s2 = makeSheet("Other", "s2", rows, 6, 1);
      [s1, s2].forEach((s) => {
        for (let r = 0; r < rows; r += 1) {
          putValue(s, r, 0, random(40) / 10);
          if (random(9)) putValue(s, r, 1, random(1000) - 500);
        }
      });
      // C reads A:B, D reads A:C, E reads A:D: written between the reads
      for (let r = 0; r < rows; r += 1) {
        if (random(3) === 0) putFormula(s1, r, 2, make(r, ["A", "B"]));
        if (random(3) === 0) putFormula(s1, r, 3, make(r, ["B", "C"]));
        if (random(3) === 0) putFormula(s1, r, 4, make(r, ["C", "D"]));
        // B of the other sheet: running totals within one column
        if (r > 0 && random(2)) putFormula(s2, r, 2, `=SUM(C$1:C${r})/9+B${r}`);
      }
      const ctx = makeCtx([s1, s2]);
      recalcAfterStructuralChange(ctx);
      groupValuesRefresh(ctx);
      for (let i = 0; i < 2; i += 1) {
        ctx.currentSheetId = i % 2 ? "s2" : "s1";
        edit(ctx, random(rows), random(2), random(100));
        ctx.luckysheetfile.forEach((sheet) =>
          sheet.data.forEach((row, r) =>
            row.forEach((cell, c) => {
              if (!cell?.f) return;
              // evaluated outside of a recalculation: nothing is kept
              const alone = evaluateFormulaText(ctx, cell.f, r, c, sheet.id);
              expect([cell.f, cell.v]).toEqual([cell.f, alone ?? 0]);
            })
          )
        );
      }
    }
  });

  test("a cell written in between is read again", () => {
    const grid = Array.from({ length: 600 }, (_, r) => [r, 1]);
    const cache = new RangeCache();
    const rect = (r2, c2 = 0) => ({ id: "s", r1: 0, c1: 0, r2, c2 });
    let reads = 0;
    const values = (r) =>
      cache.values(r, () => {
        reads += 1;
        return grid.slice(0, r.r2 + 1).map((row) => row.slice(0, r.c2 + 1));
      });
    const total = (r2) =>
      cache.fold(rect(r2), (r, c) => {
        reads += 1;
        return grid[r][c];
      }).total;
    const write = (r, c, v) => {
      grid[r][c] = v;
      cache.written("s", r, c);
    };
    values(rect(599));
    const kept = values(rect(599));
    expect(values(rect(599))).toBe(kept);
    expect(reads).toBe(2);
    write(3, 1, 9);
    expect(values(rect(599))).toBe(kept);
    write(599, 0, 9);
    expect(values(rect(599))).not.toBe(kept);
    expect(values(rect(599)).at(-1)).toEqual([9]);

    grid[599][0] = 599;
    cache.clear();
    reads = 0;
    expect(total(599)).toBe((599 * 600) / 2);
    expect(reads).toBe(600);
    expect(total(599)).toBe((599 * 600) / 2);
    expect(reads).toBe(600);
    expect(total(100)).toBe(5050);
    expect(reads).toBeLessThan(664 + 1);
    write(550, 0, 0);
    expect(total(599)).toBe((599 * 600) / 2 - 550);
    expect(total(9)).toBe(45);
    write(0, 0, 1);
    expect(total(599)).toBe((599 * 600) / 2 - 549);
  });

  test("thousands of aggregates over the same range", () => {
    const n = 3000;
    const s = makeSheet("Sheet1", "s1", n, 5);
    for (let r = 0; r < n; r += 1) {
      putValue(s, r, 0, 1);
      putFormula(s, r, 1, "=SUM(A:A)");
      putFormula(s, r, 2, `=SUM(A$1:A${r + 1})`);
      putFormula(s, r, 3, `=A${r + 1}/MEDIAN(A$1:A$${n})`);
    }
    const ctx = makeCtx([s]);
    const start = performance.now();
    edit(ctx, 0, 0, 5);
    const elapsed = performance.now() - start;
    expect([val(ctx, 9, 1), val(ctx, 9, 2), val(ctx, 9, 3)]).toEqual([
      n + 4,
      14,
      1,
    ]);
    // read cell by cell this is 22 million cells
    expect(elapsed).toBeLessThan(5000);
  });
});
