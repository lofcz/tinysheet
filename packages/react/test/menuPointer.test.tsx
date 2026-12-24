import { fireEvent, render } from "@testing-library/react";
import React from "react";
import { MenuList } from "../src/components/ui";

const items = ["a", "b"].map((id) => ({ id, label: id, onSelect: () => {} }));

it("a pointer at rest does not take the focus of the keyboard", () => {
  const { getByText } = render(
    <MenuList items={items} onClose={() => {}} autoFocus />
  );
  const [a, b] = ["a", "b"].map((id) =>
    getByText(id).closest("[role=menuitem]")!
  );
  expect(document.activeElement).toBe(a);
  // the menu opened, or scrolled, under the pointer
  fireEvent.mouseEnter(b);
  expect(document.activeElement).toBe(a);
  fireEvent.mouseMove(b);
  expect(document.activeElement).toBe(b);
  // the pointer trembles while the arrows are used
  fireEvent.keyDown(b, { key: "ArrowUp" });
  expect(document.activeElement).toBe(a);
  fireEvent.mouseMove(b);
  expect(document.activeElement).toBe(a);
});
