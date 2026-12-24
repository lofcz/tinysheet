import { functionHTMLGenerate } from "../../src/modules/formula";

test("text that is no formula comes back escaped", () => {
  const text = 'IF(="<b>x</b>"';
  const el = document.createElement("div");
  el.innerHTML = functionHTMLGenerate(text);
  expect(el.children).toHaveLength(0);
  expect(el.textContent).toBe(text);
});
