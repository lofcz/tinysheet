import { makeContext, value } from "../formula/helpers";
import { select } from "./helpers";
import { pasteClipboardContent } from "../../src/events/paste";

test("text copied together with a picture of it is pasted", () => {
  const ctx = makeContext();
  select(ctx, "A1");
  pasteClipboardContent(ctx, "", "a\tb", [{ type: "image/png" }]);
  expect([value(ctx, "A1"), value(ctx, "B1")]).toEqual(["a", "b"]);
  pasteClipboardContent(ctx, "", "", [{ type: "image/png" }]);
  expect(value(ctx, "A1")).toBe("a");
});
