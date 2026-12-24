import { cellAt, makeHost, type, val } from "../editing/historyHarness";

// What reads a cell gets the value the entry has in it (Excel): 16 typed into
// a percentage cell is 16%, digits typed into a text cell are text.
const READERS = {
  B1: "=A1*2",
  C1: "=SUM(A1:A2)",
  D1: "=A1",
  E1: "=COUNT(A1)",
  F1: "=SUBTOTAL(9,A1:A2)",
};

function sheet(fa) {
  const host = makeHost();
  host.act((d) => {
    d.luckysheetfile[0].data[0][0] = { ct: { fa, t: fa === "@" ? "s" : "n" } };
  });
  Object.entries(READERS).forEach(([a1, f]) => type(host, a1, f));
  return host;
}

test.each([
  ["0%", "16", 0.16, [0.32, 0.16, 0.16, 1, 0.16]],
  ["0%", "0.5", 0.5, [1, 0.5, 0.5, 1, 0.5]],
  ["@", "16", "16", [32, 0, "16", 0, 0]],
  ["@", "TRUE", "TRUE", ["#VALUE!", 0, "TRUE", 0, 0]],
  ["0.00", "16", 16, [32, 16, 16, 1, 16]],
])("in a cell with the format %s, %s is %p", (fa, text, value, read) => {
  const host = sheet(fa);
  type(host, "A1", text);
  expect(val(host.ctx, "A1")).toBe(value);
  expect(Object.keys(READERS).map((a1) => val(host.ctx, a1))).toEqual(read);
  expect(cellAt(host.ctx, "A1").ct.fa).toBe(fa);
});
