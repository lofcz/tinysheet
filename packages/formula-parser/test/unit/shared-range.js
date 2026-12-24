import { Parser, RangeFold, shareRange } from "../../src/index";
import { FOLD_RESULTS } from "../../src/helper/shared-range";
import CUSTOM_FUNCTIONS, { resolveFunction } from "../../src/functions";
import LIBRARY_FUNCTIONS from "../../src/functions/library";
import evaluateByOperator from "../../src/evaluate-by-operator/evaluate-by-operator";

const outcome = (call) => {
  try {
    return call();
  } catch (error) {
    return `!${error.message}`;
  }
};

const freeze = (rows) => Object.freeze(rows.map((row) => Object.freeze(row)));

describe("shared ranges", () => {
  it("no function changes the arrays it is given", () => {
    const grid = () => [
      [3, "b", null],
      [1, true, 7],
      [2, "a", 5],
      [3, "b", 1],
    ];
    const column = () => [[4], [2], [9], [2], [5]];
    const argumentLists = [
      (g) => [g],
      (_g, c) => [c],
      (_g, c) => [c, 2],
      (_g, c) => [2, c],
      (_g, c) => [2, c, 0],
      (_g, c) => [c, c],
      (g) => [3, g, 2, false],
      (_g, c) => [c, 1, c],
      (_g, c) => [c, c, c],
    ];

    [...LIBRARY_FUNCTIONS.keys(), ...Object.keys(CUSTOM_FUNCTIONS)].forEach(
      (name) => {
        argumentLists.forEach((list) => {
          const run = (g, c) =>
            outcome(() => resolveFunction(name)(...list(g, c)));
          const result = run(freeze(grid()), freeze(column()));

          expect([name, String(result)]).toEqual([
            name,
            expect.not.stringMatching(/read.only|not extensible/i),
          ]);
        });
      }
    );
  });

  it("are read by a function once per set of arguments", () => {
    const parser = new Parser();
    let reads = 0;
    const cell = (value) => ({
      valueOf() {
        reads += 1;

        return value;
      },
    });
    const range = shareRange([[cell(1)], [cell(2)]]);

    parser.on("callRangeValue", (_start, _end, _options, done) => done(range));
    const first = parser.parse("SUMPRODUCT(A1:A2,A1:A2)");
    const after = reads;

    expect(parser.parse("SUMPRODUCT(A1:A2,A1:A2)")).toEqual(first);
    expect(reads).toBe(after);
  });

  it("keep results apart by function, value and type", () => {
    const parser = new Parser();
    const range = shareRange([[1], ["1"], [true], [null], ["#N/A"], [2]]);

    parser.on("callRangeValue", (_start, _end, _options, done) => done(range));
    const value = (formula) => {
      const { result, error } = parser.parse(formula);

      return error ?? result;
    };
    const plain = new Parser();
    plain.on("callRangeValue", (_start, _end, _options, done) =>
      done(range.map((row) => row.slice()))
    );
    const expected = (formula) => {
      const { result, error } = plain.parse(formula);

      return error ?? result;
    };

    for (let pass = 0; pass < 2; pass++) {
      [
        "COUNTIF(A1:A6,1)",
        'COUNTIF(A1:A6,"1")',
        "COUNTIF(A1:A6,TRUE)",
        "COUNTIF(A1:A6,2)",
        "MATCH(1,A1:A6,0)",
        'MATCH("1",A1:A6,0)',
        "MATCH(TRUE,A1:A6,0)",
        "SUM(A1:A6)",
        "SUM(A1:A6,1)",
        "IFERROR(SUM(A1:A6),-1)",
        "COUNT(A1:A6)",
        "COUNTA(A1:A6)",
        "AGGREGATE(9,6,A1:A6)",
      ].forEach((formula) => {
        expect([formula, value(formula)]).toEqual([formula, expected(formula)]);
      });
    }
    // an array result is not kept: the caller may change it
    expect(parser.parse("UNIQUE(A1:A6)").result).not.toBe(
      parser.parse("UNIQUE(A1:A6)").result
    );
    const random = new Set(
      Array.from({ length: 20 }, () => value("RANDBETWEEN(0,1000000000)"))
    );
    expect(random.size).toBeGreaterThan(1);
  });
});

describe("RangeFold", () => {
  // small and large numbers, sums that cancel, other types
  const pool = [
    0.1,
    0.2,
    -0.3,
    1e16,
    -1e16,
    1,
    3.7,
    -2.5,
    1e-9,
    0,
    -0,
    123456.789,
    null,
    "",
    "7",
    "text",
    true,
    false,
    undefined,
    1e300,
  ];
  let seed = 7;
  const random = (n) => {
    seed = (seed * 1103515245 + 12345) % 2147483648;

    return seed % n;
  };

  it("gives what the functions give, for every beginning of a range", () => {
    for (let round = 0; round < 300; round++) {
      const values = Array.from({ length: 1 + random(12) }, () =>
        random(60) === 0 ? "#DIV/0!" : pool[random(pool.length)]
      );
      let fold = new RangeFold();

      values.forEach((value, i) => {
        fold = new RangeFold(fold);
        expect(fold.add(value)).toBe(true);
        const range = values
          .slice(0, i + 1)
          .map((v) => [v === "#DIV/0!" ? new Error("DIV/0") : v]);

        FOLD_RESULTS.forEach((finish, name) => {
          expect([name, range, outcome(() => finish(fold))]).toEqual([
            name,
            range,
            outcome(() => evaluateByOperator(name, [range])),
          ]);
        });
      });
    }
  });

  it("leaves dates to the functions", () => {
    expect(new RangeFold().add(new Date())).toBe(false);
  });

  it("answers aggregates of one range through the foldRange event", () => {
    const parser = new Parser();
    const asked = [];

    parser.on("foldRange", (reference, _options, done) => {
      asked.push(reference);
      const fold = new RangeFold();

      [2, "x", 5].forEach((v) => fold.add(v));
      done(fold);
    });
    parser.on("callRangeValue", (_start, _end, _options, done) =>
      done([[2], [5]])
    );
    expect(parser.parse("sum(A1:A3)+AVERAGE(Sheet2!A:A)").result).toBe(10.5);
    expect(asked.map((r) => [r.sheetName, r.startRow, r.endRow])).toEqual([
      [null, 0, 2],
      ["Sheet2", -1, -1],
    ]);
    expect(parser.parse("SUM(A1:A2,1)").result).toBe(8);
    parser.setFunction("SUM", () => 42);
    expect(parser.parse("SUM(A1:A3)").result).toBe(42);
    expect(asked).toHaveLength(2);
  });
});
