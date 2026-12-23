import {
  classifyFillValue,
  dateToSerial,
  generateFillSeries,
  serialToDateParts,
} from "../../src/modules/autofill";

const serial = (iso) => {
  const [y, m, d] = iso.split("-").map(Number);
  return dateToSerial(y, m - 1, d);
};
const iso = (v) => {
  const { y, m, d } = serialToDateParts(v);
  return [y, m + 1, d].map((n) => String(n).padStart(2, "0")).join("-");
};
const fill = (source, count, options) =>
  generateFillSeries(
    source.map((v) => ({
      v: typeof v === "string" ? serial(v) : v,
      ct: { fa: "yyyy-mm-dd", t: "d" },
    })),
    count,
    options
  ).map((c) => c.v);

test("ends of months continue with ends of months", () => {
  expect(fill(["2021-01-31", "2021-02-28"], 4).map(iso)).toEqual([
    "2021-03-31",
    "2021-04-30",
    "2021-05-31",
    "2021-06-30",
  ]);
  expect(fill(["2023-11-30", "2023-12-31", "2024-01-31"], 2).map(iso)).toEqual([
    "2024-02-29",
    "2024-03-31",
  ]);
  expect(
    fill(["2021-03-31", "2021-04-30"], 2, { reverse: true }).map(iso)
  ).toEqual(["2021-02-28", "2021-01-31"]);
  // three weeks and a bit apart: a series of days
  expect(fill(["2021-01-31", "2021-02-27"], 1).map(iso)).toEqual([
    "2021-03-26",
  ]);
});

test("weekday steps are counted over any distance", () => {
  const start = serial("2024-01-05");
  [1, 2, 3, 6, 7, 8, 13, 30].forEach((days) => {
    let expected = 0;
    for (let s = start + 1; s <= start + days; s += 1) {
      const { dow } = serialToDateParts(s);
      if (dow !== 0 && dow !== 6) expected += 1;
    }
    const [next] = fill([start, start + days], 1, { type: "5" });
    let left = 2 * expected || 2;
    let s = start;
    while (left > 0) {
      s += 1;
      const { dow } = serialToDateParts(s);
      if (dow !== 0 && dow !== 6) left -= 1;
    }
    expect(next).toBe(s);
  });
  const begin = Date.now();
  fill([1, 2.9e6], 1, { type: "5" });
  fill([1, 1e15], 1, { type: "5" });
  fill([1, 1e300], 1, { type: "5" });
  expect(Date.now() - begin).toBeLessThan(5000);
});

test("long texts of digits are read in linear time", () => {
  const digits = "1".repeat(32766);
  const begin = Date.now();
  for (let i = 0; i < 50; i += 1) {
    expect(classifyFillValue({ v: `${digits}x` })).toMatchObject({
      kind: "textnum",
      suffix: "x",
    });
  }
  expect(Date.now() - begin).toBeLessThan(5000);
  expect(classifyFillValue({ v: "a1b007" })).toEqual({
    kind: "textnum",
    value: 7,
    prefix: "a1b",
    suffix: "",
    width: 3,
  });
});
