import { fireEvent, render, waitFor } from "@testing-library/react";
import React from "react";
import Workbook from "../src/components/Workbook";

it("a selected picture shows a source with spaces, quotes and parentheses", async () => {
  const src = "https://example.com/photo (1) \"a'.png";
  // (jsdom drops quoted URLs with these characters: look at what is set)
  const set: string[] = [];
  const spy = jest
    .spyOn(CSSStyleDeclaration.prototype as any, "backgroundImage", "set")
    .mockImplementation((value: any) => {
      set.push(value);
    });
  try {
    const { container } = render(
      <Workbook
        lang="en"
        data={[
          {
            name: "Sheet1",
            id: "s1",
            order: 0,
            row: 10,
            column: 5,
            images: [{ id: "p", src, left: 0, top: 0, width: 10, height: 10 }],
          },
        ]}
      />
    );
    fireEvent.click(container.querySelector("#p")!);
    await waitFor(() => expect(set.length).toBeGreaterThan(0));
  } finally {
    spy.mockRestore();
  }
  expect(set[0]).toBe(
    "url(\"https://example.com/photo (1) %22a'.png\")"
  );
});
