import { makeContext, input, value } from "../formula/helpers";
import { finishGoalSeek, runGoalSeekCommand } from "../../src/modules/whatIf";

test.each([
  ["restore", 1],
  ["apply", 5],
])("Goal Seek ends on its own sheet: %s", (mode, result) => {
  const ctx = makeContext();
  input(ctx, "A1", "1");
  input(ctx, "B1", "=A1*2");
  input(ctx, "A1", "other", "id_2");
  runGoalSeekCommand(ctx, {
    setCell: { r: 0, c: 1 },
    changingCell: { r: 0, c: 0 },
    toValue: 10,
  });
  ctx.currentSheetId = "id_2";
  finishGoalSeek(ctx, mode);
  expect(value(ctx, "A1", "id_2")).toBe("other");
  expect(value(ctx, "A1", "id_1")).toBeCloseTo(result, 2);
  expect(ctx.currentSheetId).toBe("id_2");
});
