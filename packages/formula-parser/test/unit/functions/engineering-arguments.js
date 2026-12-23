import { Parser } from "../../../src";

const parser = new Parser();
parser.on("callCellValue", (cell, options, done) => done(null));

function valueOf(formula) {
  const { error, result } = parser.parse(formula);
  return error || result;
}

// Results of Excel 16; A1 is an empty cell.
describe("arguments of the engineering functions", () => {
  it.each([
    "DEC2BIN(TRUE)",
    'DEC2BIN("")',
    'DEC2HEX(255,"")',
    'HEX2BIN("FF",TRUE)',
    "ERF(TRUE)",
    'ERF(1,"")',
    'ERFC("")',
    'CONVERT(TRUE,"m","ft")',
    'CONVERT(1,TRUE,"ft")',
  ])("%s is #VALUE!", (formula) => {
    expect(valueOf(formula)).toBe("#VALUE!");
  });

  it("an empty cell is 0, not an argument left out", () => {
    expect(valueOf("DEC2BIN(10,A1)")).toBe("#NUM!");
    expect(valueOf("DEC2BIN(10)")).toBe("1010");
    expect(valueOf("ERF(1,A1)")).toBeCloseTo(-0.8427007929497149, 14);
  });

  it("a space is no digit", () => {
    expect(valueOf('BIN2DEC(" ")')).toBe("#NUM!");
    expect(valueOf('HEX2BIN(" ")')).toBe("#NUM!");
    expect(valueOf('BIN2DEC("")')).toBe(0);
  });
});
