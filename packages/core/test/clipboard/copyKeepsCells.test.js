import {
  cellAt,
  makeHost,
  parseA1,
  type,
  val,
} from "../editing/historyHarness";
import { mockClipboard, written } from "./helpers";
import { handleCopy } from "../../src/events/copy";
import {
  handlePasteSpecial,
  openPasteSpecial,
  pasteClipboardContent,
} from "../../src/events/paste";
import { insertRowCol } from "../../src/modules/rowcol";
import {
  deleteSelectedCellText,
  pasteHandlerOfPaintModel,
} from "../../src/modules/selection";
import {
  cancelPaintModel,
  startFormatPainter,
} from "../../src/modules/toolbar";

beforeEach(mockClipboard);

function book() {
  const host = makeHost();
  type(host, "A1", "5");
  type(host, "A2", "=A1*2");
  return host;
}
const at = (host, a1, run) => host.select(a1).act(run);
const copy = (host, a1) => at(host, a1, (d) => handleCopy(d));
const paste = (host, a1, clip = { ...written }) =>
  at(host, a1, (d) => pasteClipboardContent(d, clip.html, clip.text));

test("cells cleared after the copy are pasted as they were", () => {
  const host = book();
  copy(host, "A2");
  at(host, "A2", (d) => deleteSelectedCellText(d));
  paste(host, "B2");
  expect(cellAt(host.ctx, "B2").f).toBe("=B1*2");
  expect(cellAt(host.ctx, "A2")?.v).toBeUndefined();
});

test("so are cells typed over, also as values", () => {
  const host = book();
  copy(host, "A1");
  type(host, "A1", "new");
  paste(host, "C1");
  at(host, "D1", (d) => handlePasteSpecial(d, { paste: "values" }));
  expect([val(host.ctx, "C1"), val(host.ctx, "D1")]).toEqual([5, 5]);
});

test("copied formulas follow rows inserted before the paste", () => {
  const host = book();
  copy(host, "A2");
  const op = {
    type: "row",
    index: 0,
    count: 1,
    direction: "lefttop",
    id: "id_1",
  };
  host.act((d) => insertRowCol(d, op), { insertRowColOp: op });
  paste(host, "A4");
  expect(cellAt(host.ctx, "A4").f).toBe("=A3*2");
});

test("the Format Painter does not replace what was copied", () => {
  const host = book();
  copy(host, "A1");
  at(host, "A2", (d) => startFormatPainter(d, false));
  at(host, "C5", (d) => {
    pasteHandlerOfPaintModel(d, d.luckysheet_copy_save);
    cancelPaintModel(d);
  });
  expect(openPasteSpecial({ ...host.ctx })).toBe(false);
  paste(host, "D1");
  expect(val(host.ctx, "D1")).toBe(5);
});

test("a copy in another workbook of the page is pasted, not the own one", () => {
  const [one, two] = [book(), book()];
  type(two, "B3", "other");
  copy(one, "A1");
  copy(two, "B3");
  paste(one, "D1");
  expect(val(one.ctx, "D1")).toBe("other");
  expect(parseA1("D1")).toEqual({ r: 0, c: 3 });
});
