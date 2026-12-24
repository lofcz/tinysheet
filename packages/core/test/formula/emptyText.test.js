import { makeHost, type, val } from "../editing/historyHarness";
import { copy, mockClipboard, paste } from "../clipboard/helpers";

test.each(['=""', '=IF(A1>5,"big","")'])(
  "%s gives an empty text, no blank cell",
  (formula) => {
    const host = makeHost();
    type(host, "B1", formula);
    type(host, "C1", "=COUNTA(B1)");
    type(host, "C2", "=ISBLANK(B1)");
    type(host, "C3", "=ISTEXT(B1)");
    type(host, "C4", "=B1*2");
    type(host, "C5", "=SUM(B1,1)");
    const read = () =>
      ["C1", "C2", "C3", "C4", "C5"].map((a1) => val(host.ctx, a1));
    expect(read()).toEqual([1, false, true, "#VALUE!", 1]);
    // the same once B1 is calculated again
    type(host, "A1", "9");
    type(host, "A1", "");
    expect(read()).toEqual([1, false, true, "#VALUE!", 1]);
  }
);

test("a pasted one gives an empty text as well", () => {
  mockClipboard();
  const host = makeHost();
  type(host, "B1", '=""');
  type(host, "C2", "=COUNTA(B2)");
  host.act((ctx) => copy(ctx, "B1"));
  host.act((ctx) => paste(ctx, "B2"));
  expect(val(host.ctx, "B2")).toBe("");
  expect(val(host.ctx, "C2")).toBe(1);
});
