import { input, makeContext, cell } from "../formula/helpers";
import {
  cellCss,
  parseClipboardHtml,
  rangeToClipboard,
} from "../../src/modules/clipboard";
import { openPasteSpecial } from "../../src/events/paste";
import { cut, mockClipboard, select } from "./helpers";

test("styles of a workbook add no declarations to the copied html", () => {
  const ctx = makeContext();
  input(ctx, "A1", "a");
  Object.assign(cell(ctx, "A1"), {
    bg: "url(https://example.com/a.png)",
    fc: "red;background-image:url(https://example.com/b.png)",
    fs: "10;background:url(https://example.com/c.png)",
    ff: 'x";background:url(https://example.com/d.png);y:"',
    rt: "1;background:url(https://example.com/e.png)",
  });
  ctx.config.borderInfo = [
    {
      rangeType: "cell",
      value: {
        row_index: 0,
        col_index: 0,
        l: { style: 1, color: "red;background:url(https://example.com/f.png)" },
      },
    },
  ];
  const { html } = rangeToClipboard(ctx, "id_1", [
    { row: [0, 0], column: [0, 0] },
  ]);
  const doc = new DOMParser().parseFromString(html, "text/html");
  const td = doc.querySelector("td");
  expect(td.style.background).toBe("");
  expect(td.style.backgroundImage).toBe("");
  expect(td.style.color).toBe("");
});

test("colours and fonts still get through", () => {
  expect(
    cellCss({ bg: "#ff0", fc: "rgb(1, 2, 3)", fs: 11, ff: "Times New Roman" })
  ).toBe(
    'color:#010203;background:#ffff00;font-size:11pt;font-family:"Times New Roman";white-space:nowrap'
  );
  expect(parseClipboardHtml("<table><tr><td>a</table>").cells).toHaveLength(1);
});

test("a cut has no Paste Special", () => {
  mockClipboard();
  const ctx = makeContext();
  input(ctx, "A1", "1");
  cut(ctx, "A1");
  select(ctx, "C1");
  expect(openPasteSpecial(ctx)).toBe(false);
  expect(ctx.showPasteSpecial).toBeFalsy();
});
