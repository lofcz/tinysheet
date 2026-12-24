import { makeContext } from "../formula/helpers";
import {
  isSheetProtected,
  protectSheet,
  setAllowEditRanges,
  verifyProtectionPassword,
} from "../../src/modules/protection";

it("a password of a range in plain text stays as its hash", async () => {
  const ctx = makeContext();
  setAllowEditRanges(ctx, "id_1", [
    { name: "Plain", sqref: "$A$1", password: "secret" },
    { name: "Hashed", sqref: "$B$1", password: "old", legacyHash: "CE4B" },
    { name: "Open", sqref: "$C$1" },
  ]);
  protectSheet(ctx, "id_1");
  expect(isSheetProtected(ctx, "id_1")).toBe(true);
  const [plain, hashed, open] =
    ctx.luckysheetfile[0].config.authority.allowRangeList;
  expect(plain.password).toBeUndefined();
  expect(await verifyProtectionPassword(plain, "secret")).toBe(true);
  expect(await verifyProtectionPassword(plain, "other")).toBe(false);
  expect(hashed).toEqual({ name: "Hashed", sqref: "$B$1", legacyHash: "CE4B" });
  expect(open).toEqual({ name: "Open", sqref: "$C$1" });
});
