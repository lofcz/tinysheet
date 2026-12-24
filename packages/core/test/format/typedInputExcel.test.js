import { parseInput, setInputSeparators } from "../../src/modules/inputParse";
import recorded from "./typedInputExcel.json";

/*
 * What Excel made of typed texts under three regional settings, recorded with
 * Range.Value by numfmt (test/tables/parseValue-excel-*.json, MIT), up to two
 * texts of each shape. Icelandic writes 1.234,5 and 24.12.2026.
 * Left out: currencies and English month names in the other two, which are
 * read here on purpose, and names in Icelandic.
 */
const SETTINGS = {
  "en-us": { decimal: ".", group: "," },
  "en-gb": { decimal: ".", group: ",", dayFirst: true },
  "is-is": { decimal: ",", group: "." },
};
const now = new Date(2026, 5, 1);

describe("typed texts are read as in Excel", () => {
  afterEach(() => setInputSeparators({ decimal: ".", group: "," }));

  test.each(Object.keys(SETTINGS))("%s", (locale) => {
    setInputSeparators(SETTINGS[locale]);
    const differences = recorded[locale].filter(([text, expected]) => {
      const read = parseInput(text, { now });
      const v = read.type === "text" ? null : read.v;
      if (typeof v !== "number" || expected === null) return v !== expected;
      return Math.abs(v - expected) > 1e-12 * Math.max(1, Math.abs(expected));
    });
    expect(differences).toEqual([]);
  });
});
