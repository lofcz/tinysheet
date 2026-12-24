import { makeContext, input, cell, value } from "../formula/helpers";
import {
  goToLink,
  isLinkValid,
  removeHyperlink,
  saveHyperlink,
  showLinkCard,
} from "../../src/modules/hyperlink";

function linked(link, extra = {}) {
  const ctx = makeContext({ rows: 60, cols: 30 });
  ctx.visibledatarow = Array.from({ length: 60 }, (_, i) => (i + 1) * 20);
  ctx.visibledatacolumn = Array.from({ length: 30 }, (_, i) => (i + 1) * 74);
  ctx.cellmainHeight = 200;
  ctx.cellmainWidth = 300;
  ctx.scrollTop = 0;
  ctx.scrollLeft = 0;
  ctx.luckysheetfile[0].hyperlink = { "0_0": link };
  Object.assign(ctx, extra);
  return ctx;
}

const follow = (ctx, { linkType, linkAddress }) => {
  const bars = [
    { scrollLeft: 0, scrollTop: 0 },
    { scrollLeft: 0, scrollTop: 0 },
  ];
  goToLink(ctx, 0, 0, linkType, linkAddress, bars[0], bars[1]);
  return bars;
};

describe("web links", () => {
  const opened = (linkAddress) => {
    const open = jest.spyOn(window, "open").mockImplementation(() => null);
    const link = { linkType: "webpage", linkAddress };
    follow(linked(link), link);
    const { calls } = open.mock;
    open.mockRestore();
    return calls;
  };

  test("open without access to this page", () => {
    expect(opened("https://example.com/a")).toEqual([
      ["https://example.com/a", "_blank", "noopener"],
    ]);
  });

  test("keep their scheme, others get https", () => {
    expect(opened("example.com/a")[0][0]).toBe("https://example.com/a");
    expect(opened("example.com:8080")[0][0]).toBe("https://example.com:8080");
    expect(opened("HTTP://example.com")[0][0]).toBe("HTTP://example.com");
    expect(opened("mailto:a@example.com")[0][0]).toBe("mailto:a@example.com");
  });

  test("other schemes are not opened", () => {
    expect(opened("javascript:alert(1)")).toEqual([]);
    expect(opened("data:text/html,x")).toEqual([]);
    expect(opened(" java\nscript:alert(1)")).toEqual([]);
    expect(opened("file:///etc/passwd")).toEqual([]);
  });
});

describe("link addresses", () => {
  const ctx = makeContext();
  const valid = (address) => isLinkValid(ctx, "webpage", address).isValid;

  test("ports, fragments, queries and other letters are part of an address", () => {
    expect(valid("example.com")).toBe(true);
    expect(valid("https://example.com:8080/a?b=c&d=e#part")).toBe(true);
    expect(valid("https://cs.wikipedia.org/wiki/Škola_(budova)")).toBe(true);
    expect(valid("http://www.háčky.cz/~user/a+b")).toBe(true);
    expect(valid("mailto:someone@example.com")).toBe(true);
  });

  test("texts that are no address", () => {
    expect(valid("")).toBe(false);
    expect(valid("two words")).toBe(false);
    expect(valid("!!!")).toBe(false);
    expect(valid("javascript:alert(1)")).toBe(false);
    expect(valid("https://")).toBe(false);
  });

  test("a long address is checked at once", () => {
    const start = Date.now();
    expect(valid(`${"a".repeat(60)}!`)).toBe(false);
    expect(Date.now() - start).toBeLessThan(5000);
  });
});

describe("links to a place in the workbook", () => {
  test("scroll down to the cell", () => {
    const link = { linkType: "cellrange", linkAddress: "B50" };
    const ctx = linked(link);
    follow(ctx, link);
    expect(ctx.luckysheet_select_save).toMatchObject([
      { row: [49, 49], column: [1, 1] },
    ]);
    expect(ctx.scrollTop).toBeGreaterThan(0);
    expect(ctx.scrollLeft).toBe(0);
  });

  test("select the cell on the other sheet", () => {
    const link = { linkType: "cellrange", linkAddress: "'My Sheet'!C3" };
    const ctx = linked(link);
    follow(ctx, link);
    expect(ctx.currentSheetId).toBe("id_2");
    expect(ctx.luckysheet_select_save).toMatchObject([
      { row: [2, 2], column: [2, 2] },
    ]);
  });

  test("sheet names are not case-sensitive", () => {
    const link = { linkType: "sheet", linkAddress: "MY SHEET" };
    const ctx = linked(link);
    follow(ctx, link);
    expect(ctx.currentSheetId).toBe("id_2");
  });
});

describe("the linked cell", () => {
  test("keeps its number and formula when the text stays", () => {
    const ctx = makeContext();
    input(ctx, "A1", "5");
    input(ctx, "A2", "=A1*2");
    saveHyperlink(ctx, 0, 0, "5", "webpage", "https://example.com");
    saveHyperlink(ctx, 1, 0, "10", "webpage", "https://example.com");
    expect(value(ctx, "A1")).toBe(5);
    expect(cell(ctx, "A2")).toMatchObject({ v: 10, f: "=A1*2", un: 1 });
    expect(ctx.luckysheetfile[0].hyperlink["1_0"].linkAddress).toBe(
      "https://example.com"
    );
  });

  test("a new text replaces a formula and rich text", () => {
    const ctx = makeContext();
    input(ctx, "A2", "=1+1");
    ctx.luckysheetfile[0].data[0][0] = {
      ct: { fa: "General", t: "inlineStr", s: [{ v: "a" }, { v: "b", bl: 1 }] },
    };
    ctx.visibledatarow = [20, 40];
    ctx.visibledatacolumn = [74];
    showLinkCard(ctx, 0, 0, true);
    expect(ctx.linkCard.originText).toBe("ab");
    saveHyperlink(ctx, 0, 0, "ab", "webpage", "example.com");
    expect(cell(ctx, "A1").ct.s).toHaveLength(2);
    saveHyperlink(ctx, 0, 0, "new", "webpage", "example.com");
    saveHyperlink(ctx, 1, 0, "new", "webpage", "example.com");
    expect(cell(ctx, "A1")).toMatchObject({ v: "new", m: "new" });
    expect(cell(ctx, "A1").ct.s).toBeUndefined();
    expect(cell(ctx, "A2").f).toBeUndefined();
  });

  test("removing the link clears the formats, not formula, note and merge", () => {
    const ctx = makeContext();
    const kept = {
      v: 45306,
      f: "=TODAY()",
      ps: { value: "note" },
      mc: { r: 0, c: 0, rs: 1, cs: 2 },
    };
    ctx.luckysheetfile[0].data[0][0] = {
      ...kept,
      m: "2024-01-15",
      ct: { fa: "yyyy-mm-dd", t: "d" },
      fc: "rgb(0, 0, 255)",
      un: 1,
      hl: { r: 0, c: 0, id: "id_1" },
    };
    ctx.luckysheetfile[0].hyperlink = {
      "0_0": { linkType: "webpage", linkAddress: "a.b" },
    };
    removeHyperlink(ctx, 0, 0);
    // Microsoft: Hyperlinks.Delete is Clear Hyperlinks plus Clear Formats
    expect(cell(ctx, "A1")).toEqual({
      ...kept,
      m: "45306",
      ct: { fa: "General", t: "n" },
    });
    expect(ctx.luckysheetfile[0].hyperlink).toEqual({});
  });
});
