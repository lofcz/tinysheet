import { notePlainText } from "../../src";

// Node and workers have no DOM: the text must not depend on one
const { DOMParser } = globalThis;
beforeAll(() => {
  delete globalThis.DOMParser;
});
afterAll(() => {
  globalThis.DOMParser = DOMParser;
});

test.each([
  ["one<br>two &amp; three<div>four</div>", "one\ntwo & three\nfour"],
  ["<div>a</div><div><br></div><div>b</div>", "a\n\nb"],
  ["a<div>b<br></div>", "a\nb"],
  ["<p>a</p><p>b&nbsp;c</p><br>", "a\nb c\n"],
  ['<div title="1 > 0">a<b>b</b>&lt;c&gt;&#33;&#x263A;</div>', "ab<c>!☺"],
  ["a<br/>b<!-- x > y -->c", "a\nbc"],
  ["<br>1 < 2 and 3<4 & more", "\n1 < 2 and 3<4 & more"],
  ["<br>", ""],
  ["<div>unclosed<span title='x", "unclosed"],
])("%j reads as %j", (markup, text) => {
  expect(notePlainText(markup)).toBe(text);
});

test.each(["1 < 2", "a & b", "<b>not saved by the editor</b>", "", "x\ny"])(
  "plain text %j stays as it is",
  (text) => {
    expect(notePlainText(text)).toBe(text);
  }
);

test("hostile markup is read in linear time without deep recursion", () => {
  const started = Date.now();
  expect(notePlainText("<div>".repeat(200000) + "x")).toBe("x");
  notePlainText("<br>" + "<a b='".repeat(100000));
  notePlainText("<br>" + "<!--".repeat(200000));
  notePlainText("<div>" + "<b>".repeat(500) + "</i>".repeat(200000));
  expect(Date.now() - started).toBeLessThan(5000);
});
