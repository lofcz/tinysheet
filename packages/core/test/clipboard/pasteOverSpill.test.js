import {
  cellAt,
  expectUndoRedo,
  makeHost,
  type,
  val,
} from "../editing/historyHarness";
import clipboard from "../../src/modules/clipboard";
import { handleCopy } from "../../src/events/copy";
import {
  handlePasteSpecial,
  pasteClipboardContent,
} from "../../src/events/paste";

// What is pasted over an array formula and its spill counts at once.
const clip = {};
beforeAll(() => {
  document.execCommand = () => true;
  jest.spyOn(clipboard, "writeHtml").mockImplementation((html, text) => {
    Object.assign(clip, { html, text });
  });
});

function sheet() {
  const host = makeHost();
  type(host, "B2", "=SEQUENCE(2,2,100)");
  type(host, "G1", "=SUM(B2:C3)");
  type(host, "G2", "=C3");
  [
    ["E1", "1"],
    ["F1", "2"],
    ["E2", "3"],
    ["F2", "4"],
  ].forEach(([a1, text]) => type(host, a1, text));
  expect(val(host.ctx, "G1")).toBe(406);
  return host;
}

const copy = (host, from, to) => {
  host.select(from, to);
  host.act((d) => {
    handleCopy(d);
  });
};
const html =
  "<table><tr><td>1</td><td>2</td></tr><tr><td>3</td><td>4</td></tr></table>";

test.each([
  ["text", (d) => pasteClipboardContent(d, "", "1\t2\n3\t4")],
  ["cells of another program", (d) => pasteClipboardContent(d, html, "")],
  ["copied cells", (d) => pasteClipboardContent(d, clip.html, clip.text)],
  ["copied values", (d) => handlePasteSpecial(d, { paste: "values" })],
])("%s", (_what, paste) => {
  const host = sheet();
  copy(host, "E1", "F2");
  host.select("B2");
  expectUndoRedo(host, () => {
    host.act((d) => {
      paste(d);
    });
  });
  expect(["B2", "C2", "B3", "C3"].map((a) => val(host.ctx, a))).toEqual([
    1, 2, 3, 4,
  ]);
  expect(val(host.ctx, "G1")).toBe(10);
  expect(val(host.ctx, "G2")).toBe(4);
});

test("an array turned into its values", () => {
  const host = sheet();
  copy(host, "B2", "C3");
  host.act((d) => {
    handlePasteSpecial(d, { paste: "values" });
  });
  expect(cellAt(host.ctx, "B2").f).toBeUndefined();
  expect(cellAt(host.ctx, "C3")).toMatchObject({ v: 103, m: "103" });
  expect(val(host.ctx, "G1")).toBe(406);
  expect(val(host.ctx, "G2")).toBe(103);
});

test("a merged area a paste takes away stays away when the sheet grows", () => {
  const host = makeHost();
  type(host, "A1", "=SEQUENCE(1,4)");
  host.act((d) => {
    d.luckysheetfile[0].config.merge = { "2_6": { r: 2, c: 6, rs: 1, cs: 2 } };
    d.config = d.luckysheetfile[0].config;
    d.luckysheetfile[0].data[2][6] = { mc: { r: 2, c: 6, rs: 1, cs: 2 } };
    d.luckysheetfile[0].data[2][7] = { mc: { r: 2, c: 6 } };
  });
  copy(host, "A1", "B1");
  host.select("G3", "H3");
  host.act((d) => pasteClipboardContent(d, clip.html, clip.text));
  const sheet = host.ctx.luckysheetfile[0];
  expect(sheet.data[0].length).toBeGreaterThan(8);
  expect(sheet.config.merge).toEqual({});
  expect(host.ctx.config.merge).toEqual({});
  expect(cellAt(host.ctx, "G3")).not.toHaveProperty("mc");
  expect(["G3", "H3", "J3"].map((a) => val(host.ctx, a))).toEqual([1, 2, 4]);
});

test("a pasted formula is shown when an array that reads it grows the sheet", () => {
  const host = makeHost();
  type(host, "A1", "3");
  type(host, "B1", "=A1+1");
  type(host, "F12", "=SEQUENCE(E1+1)");
  copy(host, "B1", "B1");
  host.select("E1");
  type(host, "D1", "3");
  host.act((d) => pasteClipboardContent(d, clip.html, clip.text));
  expect(cellAt(host.ctx, "E1")).toMatchObject({ f: "=D1+1", v: 4, m: "4" });
  expect(val(host.ctx, "F16")).toBe(5);
});
