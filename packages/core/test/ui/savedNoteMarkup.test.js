import {
  buildPrintJob,
  defaultContext,
  findAllMatches,
  renderPrintPage,
} from "../../src";

/** A note as the editor used to save it. */
const SAVED = "one<br>two &amp; three<div>four</div>";
const TEXT = "one\ntwo & three\nfour";

function withNote(comments) {
  const ctx = defaultContext({});
  ctx.defaultrowlen = 19;
  ctx.defaultcollen = 73;
  ctx.currentSheetId = "s1";
  const data = Array.from({ length: 20 }, () => Array(8).fill(null));
  data[1][1] = { v: 1, m: "1", ps: { value: SAVED, isShow: true } };
  data[19][7] = { v: 1, m: "1" }; // the page reaches beyond the note
  ctx.luckysheetfile = [
    { name: "Data", id: "s1", order: 0, data, pageSetup: { comments } },
  ];
  ctx.luckysheet_select_save = [
    { row: [0, 0], column: [0, 0], row_focus: 0, column_focus: 0 },
  ];
  return ctx;
}

describe("a note saved as editor markup", () => {
  test("prints as text at the end of the sheet", () => {
    const { pages } = buildPrintJob(withNote("atEnd"));
    expect(pages[pages.length - 1].notes).toEqual([{ ref: "B2", text: TEXT }]);
  });

  test("prints as text beside its cell", () => {
    const ctx = withNote("asDisplayed");
    const page = renderPrintPage(ctx, buildPrintJob(ctx), 0);
    expect(page.querySelector(".fortune-print-note").textContent).toBe(TEXT);
  });

  test("is found by its text, not its markup", () => {
    const ctx = withNote("none");
    const found = (text) =>
      findAllMatches(ctx, text, { lookIn: "notes" }).length;
    expect(found("two & three")).toBe(1);
    expect(found("div")).toBe(0);
    expect(found("&amp;")).toBe(0);
  });
});
