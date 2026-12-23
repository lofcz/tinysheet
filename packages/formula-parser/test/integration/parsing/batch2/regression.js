import { workbook } from "./workbook.mjs";

// Microsoft's LINEST example 3/4 (office building valuation), A1:E12.
const BUILDINGS = [
  ["Floor space", "Offices", "Entrances", "Age", "Value"],
  [2310, 2, 2, 20, 142000],
  [2333, 2, 2, 12, 144000],
  [2356, 3, 1.5, 33, 151000],
  [2379, 3, 2, 43, 150000],
  [2402, 2, 3, 53, 139000],
  [2425, 4, 2, 23, 169000],
  [2448, 2, 1.5, 99, 126000],
  [2471, 2, 2, 34, 142900],
  [2494, 3, 3, 23, 163000],
  [2517, 4, 4, 55, 169000],
  [2540, 2, 3, 22, 149000],
];

// G1:H12 month / cost (TREND example), I1:J6 month / units (GROWTH, LOGEST).
const COSTS = [
  133890, 135000, 135790, 137300, 138130, 139100, 139900, 141120, 141890,
  143230, 144000, 145290,
];
const UNITS = [33100, 47300, 69000, 102000, 150000, 220000];
const SHEET = BUILDINGS.map((row, i) => [
  ...row,
  null,
  i + 1,
  COSTS[i] ?? null,
  i < 6 ? i + 11 : null,
  i < 6 ? UNITS[i] : null,
]);

function expectClose(actual, expected, digits = 6) {
  expect(Array.isArray(actual)).toBe(true);
  expect(actual.length).toBe(expected.length);
  expected.forEach((row, i) => {
    expect(actual[i].length).toBe(row.length);
    row.forEach((v, j) => {
      if (typeof v === "number") {
        const scale = Math.max(1, Math.abs(v));
        expect(Math.abs(actual[i][j] - v) / scale).toBeLessThan(10 ** -digits);
      } else {
        expect(actual[i][j]).toBe(v);
      }
    });
  });
}

describe(".parse() regression functions", () => {
  const value = workbook(SHEET);

  describe("LINEST", () => {
    it("returns slope and intercept", () => {
      expect(value("LINEST({1,9,5,7},{0,4,2,3})")).toEqual([[2, 1]]);
      expect(
        value(
          "SUM(LINEST({3100;4500;4400;5400;7500;8100},{1;2;3;4;5;6})*{9,1})"
        )
      ).toBeCloseTo(11000, 6);
      expectClose(value("LINEST({3,5,7})"), [[2, 1]]);
    });

    it("multiple regression with statistics (Microsoft example)", () => {
      expectClose(value("LINEST(E2:E12,A2:D12,TRUE,TRUE)"), [
        [-234.2371645, 2553.21066, 12529.76817, 27.64138737, 52317.83051],
        [13.26801148, 530.6691519, 400.0668382, 5.429374042, 12237.3616],
        [0.996747993, 970.5784629, "#N/A", "#N/A", "#N/A"],
        [459.7536742, 6, "#N/A", "#N/A", "#N/A"],
        [1732393319, 5652135.316, "#N/A", "#N/A", "#N/A"],
      ]);
    });

    it("const = FALSE forces the line through the origin", () => {
      expectClose(value("LINEST({2,4,6.5},{1,2,3},FALSE)"), [
        [(2 + 8 + 19.5) / 14, 0],
      ]);
      const stats = value("LINEST({2,4,6.5},{1,2,3},FALSE,TRUE)");
      expect(stats[1][1]).toBe("#N/A");
      expect(stats[3][1]).toBe(2);
    });

    it("drops collinear variables", () => {
      const result = value("LINEST({3;5;7;10},{1,2;2,4;3,6;4.5,9},TRUE,TRUE)");
      // The second column is 2x the first: Excel keeps the longer one.
      expect(result[0][1]).toBe(0);
      expect(result[1][1]).toBe(0);
      expect(result[3][1]).toBe(2);
      expectClose(value("LINEST({1;2;3;5},{1,2;2,4;3,6;4,8})"), [
        [0.65, 0, -0.5],
      ]);
      // Excel 16 drops a predictor 1.68E-6 off and keeps one 1.69E-6 off.
      const near = (d) =>
        value(`LINEST({1;2;3;5},{1,1;2,${2 + d};3,3;4,${4 + d}})`)[0][1];
      expect(near(1.68e-6)).toBe(0);
      expect(near(1.69e-6)).not.toBe(0);
    });

    it("keeps the digits of nearly collinear data (NIST Longley)", () => {
      const rows = [
        "83,234289,2356,1590,107608,1947",
        "88.5,259426,2325,1456,108632,1948",
        "88.2,258054,3682,1616,109773,1949",
        "89.5,284599,3351,1650,110929,1950",
        "96.2,328975,2099,3099,112075,1951",
        "98.1,346999,1932,3594,113270,1952",
        "99,365385,1870,3547,115094,1953",
        "100,363112,3578,3350,116219,1954",
        "101.2,397469,2904,3048,117388,1955",
        "104.6,419180,2822,2857,118734,1956",
        "108.4,442769,2936,2798,120445,1957",
        "110.8,444546,4681,2637,121950,1958",
        "112.6,482704,3813,2552,123366,1959",
        "114.2,502601,3931,2514,125368,1960",
        "115.7,518173,4806,2572,127852,1961",
        "116.9,554894,4007,2827,130081,1962",
      ];
      const y =
        "60323;61122;60171;61187;63221;63639;64989;63761;66019;67857;68169;66513;68655;69564;69331;70551";
      const fit = value(`LINEST({${y}},{${rows.join(";")}},TRUE,TRUE)`);
      const certified = [
        1829.15146461355, -0.0511041056535807, -1.03322686717359,
        -2.02022980381683, -0.035819179292591, 15.0618722713733,
        -3482258.63459582,
      ];
      certified.forEach((x, i) =>
        expect(Math.abs(fit[0][i] / x - 1)).toBeLessThan(1e-10)
      );
      expect(Math.abs(fit[1][0] / 455.478499142212 - 1)).toBeLessThan(1e-10);
    });

    it("reports a fit without residuals like Excel", () => {
      const stats = value("LINEST({1,2},{1,2},TRUE,TRUE)");
      expectClose(stats, [
        [1, 0],
        [0, 0],
        [1, 0],
        ["#NUM!", 0],
        [0.5, 0],
      ]);
      expect(value("LINEST({2,4,6},,TRUE,TRUE)")[3][0]).toBe("#NUM!");
      expect(value("LINEST({5,5,5},,TRUE,TRUE)")[2][0]).toBe(1);
      expect(value("LINEST({1,TRUE,3})")).toBe("#VALUE!");
      expect(value('LINEST({1,"2",3})')).toBe("#VALUE!");
    });

    it("row-oriented data and errors", () => {
      expectClose(value("LINEST({1,9,5,7},{0,4,2,3})"), [[2, 1]]);
      expect(value('LINEST({1,"a",3})')).toBe("#VALUE!");
      expect(value("LINEST({1,2,3},{1,2})")).toBe("#REF!");
    });
  });

  describe("LOGEST", () => {
    it("fits y = b*m^x (Microsoft example)", () => {
      const result = value("LOGEST(J1:J6,I1:I6,TRUE,TRUE)");
      expectClose([result[0]], [[1.463275628, 495.3047702]]);
      expect(result[2][0]).toBeGreaterThan(0.9998);
      expect(result[3][1]).toBe(4);
    });

    it("requires positive y values", () => {
      expect(value("LOGEST({1,-2,3})")).toBe("#NUM!");
    });
  });

  describe("TREND", () => {
    it("fits the known points (Microsoft example)", () => {
      const fitted = value("TREND(H1:H12,G1:G12)");
      expect(fitted.length).toBe(12);
      expect(fitted[0][0]).toBeCloseTo(133953.3333, 3);
      expect(fitted[11][0]).toBeCloseTo(145153.3333, 3);
    });

    it("predicts new x values", () => {
      expectClose(value("TREND(H1:H12,G1:G12,{13;14;15;16;17})"), [
        [146171.5152],
        [147189.697],
        [148207.8788],
        [149226.0606],
        [150244.2424],
      ]);
      expectClose(value("TREND({1,2,3},{1,2,3},{4,5})"), [[4, 5]]);
      expectClose(value("TREND({2;4;6},,{4})"), [[8]]);
    });

    it("multiple variables", () => {
      const predicted = value("TREND(E2:E12,A2:D12,{2500,3,2,25})");
      expect(predicted.length).toBe(1);
      expect(predicted[0][0]).toBeCloseTo(
        52317.83051 +
          27.64138737 * 2500 +
          12529.76817 * 3 +
          2553.21066 * 2 -
          234.2371645 * 25,
        2
      );
    });
  });

  describe("GROWTH", () => {
    it("matches Microsoft's example", () => {
      expectClose(
        value("GROWTH(J1:J6,I1:I6)"),
        [
          [32618.20377],
          [47729.42261],
          [69841.30086],
          [102197.0734],
          [149542.4867],
          [218821.8762],
        ],
        8
      );
      expectClose(
        value("GROWTH(J1:J6,I1:I6,{17;18})"),
        [[320196.7184], [468536.0512]],
        8
      );
    });
  });

  describe("FREQUENCY", () => {
    it("counts values per bin plus an overflow bin", () => {
      expect(
        value("FREQUENCY({79;85;78;85;50;81;95;88;97},{70;79;89})")
      ).toEqual([[1], [2], [4], [2]]);
    });

    it("handles unsorted bins, text and empty bins", () => {
      expect(value("FREQUENCY({1,2,3,4,5},{4,2})")).toEqual([[2], [2], [1]]);
      expect(value('FREQUENCY({1,"a",3,TRUE},{2})')).toEqual([[1], [1]]);
      expect(value('FREQUENCY({1,2,3},{"x"})')).toEqual([[0], [3]]);
      expect(value("FREQUENCY({1,5,7},{1,#DIV/0!})")).toEqual([[1], [2]]);
      expect(value("FREQUENCY({1,2,2,3},{2,2})")).toEqual([[3], [0], [1]]);
    });
  });

  describe("FORECAST.ETS", () => {
    it("continues a linear trend exactly", () => {
      expect(
        value(
          "FORECAST.ETS(15,{5;7;9;11;13;15;17;19;21;23;25;27},{1;2;3;4;5;6;7;8;9;10;11;12})"
        )
      ).toBeCloseTo(33, 6);
    });

    it("continues a seasonal pattern with trend", () => {
      // y = 10 + t + season{0,5,-3,-2}, 4 seasons of 4.
      const t = Array.from({ length: 16 }, (_, i) => i + 1);
      const season = [0, 5, -3, -2];
      const y = t.map((x, i) => 10 + x + season[i % 4]);
      const values = `{${y.join(";")}}`;
      const timeline = `{${t.join(";")}}`;

      expect(value(`FORECAST.ETS.SEASONALITY(${values},${timeline})`)).toBe(4);
      expect(value(`FORECAST.ETS(18,${values},${timeline})`)).toBeCloseTo(
        10 + 18 + 5,
        4
      );
      expect(value(`FORECAST.ETS(19,${values},${timeline},4)`)).toBeCloseTo(
        10 + 19 - 3,
        4
      );
      expect(value(`FORECAST.ETS.STAT(${values},${timeline},8)`)).toBe(1);
      expect(
        value(`FORECAST.ETS.CONFINT(18,${values},${timeline})`)
      ).toBeCloseTo(0, 4);
    });

    it("validates the timeline and target", () => {
      expect(value("FORECAST.ETS(2,{1;2;3;4},{1;2;3;4})")).toBe("#NUM!");
      expect(value("FORECAST.ETS(9,{1;2;3;4},{1;2;3})")).toBe("#N/A");
      expect(value("FORECAST.ETS(9,{1;2;3;4},{1;2;3.3;4})")).toBe("#NUM!");
      expect(value("FORECAST.ETS.STAT({1;2;3;4},{1;2;3;4},9)")).toBe("#NUM!");
    });

    it("rejects a timeline that is mostly gaps at once", () => {
      const started = Date.now();
      expect(value("FORECAST.ETS(100001,{1;2;3},{1;2;100000})")).toBe("#NUM!");
      expect(value("FORECAST.ETS(100001,{1;2;3},{1;2;4000000000})")).toBe(
        "#NUM!"
      );
      expect(Date.now() - started).toBeLessThan(5000);
    });

    it("fills gaps and aggregates duplicates", () => {
      // Missing t=3 is interpolated; duplicate t=2 is averaged.
      expect(
        value("FORECAST.ETS(7,{1;1;3;4;5;6},{1;2;2;4;5;6},0)")
      ).toBeCloseTo(7, 4);
      expect(
        value("FORECAST.ETS.CONFINT(8,{1;2;3;4},{1;2;3;4},0.95,0)")
      ).toBeCloseTo(0, 6);
    });
  });
});
