import { verifyProtectionPassword } from "../../src/modules/protectionHash";

test.each([
  ["a salt that is not base64", { saltValue: "*" }],
  ["more rounds than Office allows", { spinCount: 4294967295 }],
  ["a negative count", { spinCount: -1 }],
  ["a count that is no number", { spinCount: "x" }],
])(
  "%s: no password matches",
  async (_name, extra) => {
    const stored = {
      algorithmName: "SHA-512",
      hashValue: "AAAA",
      saltValue: "AAAA",
      spinCount: 1,
      ...extra,
    };
    await expect(verifyProtectionPassword(stored, "x")).resolves.toBe(false);
  },
  5000
);
