import test from "node:test";
import assert from "node:assert/strict";
import { csvToSheet, sniffDelimiter } from "../dist/index.js";

const lines = (count, line) => Array(count).fill(line).join("\r\n");

test("decimal commas are not taken for the delimiter", () => {
  assert.equal(sniffDelimiter(`a;b\r\n${lines(20, "1,5;2,5")}`), ";");
  assert.equal(sniffDelimiter(lines(3, "1 234,50;2,5 Kč;-3,0")), ";");
  assert.equal(sniffDelimiter(lines(3, "1,5\t2,5")), "\t");
  const { celldata } = csvToSheet(`a;b\r\n${lines(20, "1,5;2,5")}`);
  assert.equal(celldata.find((x) => x.r === 1 && x.c === 1).v.v, 2.5);
});

test("commas inside texts are not taken for the delimiter", () => {
  assert.equal(sniffDelimiter(lines(3, "Novák, Jan;5")), ";");
  assert.equal(sniffDelimiter('a;"x,y,z"\nb;"q,w,e"'), ";");
  assert.equal(sniffDelimiter('"x,y,z";a\n"q,w,e";b'), ";");
});

test("comma files stay comma files", () => {
  assert.equal(sniffDelimiter("a,b\n1,2\n3,4"), ",");
  assert.equal(sniffDelimiter("a, b, c\n1, 2, 3"), ",");
  assert.equal(sniffDelimiter('id,note\n1,"x;y"\n2,"z;w"'), ",");
  assert.equal(sniffDelimiter("1,x;y\n2,z;w"), ",");
  assert.equal(sniffDelimiter('5" pipe,3\n6" pipe,4'), ",");
  assert.equal(sniffDelimiter("x"), ",");
});
