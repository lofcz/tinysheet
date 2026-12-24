import { fireEvent, render } from "@testing-library/react";
import React from "react";
import { Workbook, WorkbookInstance } from "../src";
import { showRibbonItem } from "./ribbonHelpers";

export const num = (r: number, c: number, v: number, more = {}) => ({
  r,
  c,
  v: { v, m: String(v), ct: { fa: "General", t: "n" }, ...more },
});

export function open(sheets: any[], settings: any = {}) {
  const ref = React.createRef<WorkbookInstance>();
  const view = render(
    <Workbook ref={ref} lang="en" data={sheets} {...settings} />
  );
  const command = (id: string) =>
    showRibbonItem(view.container, id)!.querySelector<HTMLElement>("button")!;
  const sheet = (id = "s1") => ref.current!.getSheet({ id });
  const press = (key: string, more = {}) =>
    fireEvent.keyDown(view.container.querySelector(".luckysheet-cell-input")!, {
      key,
      ...more,
    });
  const primary = () =>
    fireEvent.click(
      document.querySelector(".ts-dialog-footer .ts-btn--primary")!
    );
  return { ...view, ref, command, sheet, press, primary };
}
export const type = (el: Element, value: string) =>
  fireEvent.change(el, { target: { value } });

const cells = [];
for (let r = 0; r < 60; r += 1) cells.push(num(r, 0, r), num(r, 1, r * 2));
export const book = (more: any = {}) => ({
  name: "Sheet1",
  id: "s1",
  order: 0,
  celldata: cells,
  ...more,
});
export const second = {
  name: "Sheet2",
  id: "s2",
  order: 1,
  celldata: [num(0, 0, 1)],
};

export const alertText = () =>
  document.querySelector(".ts-dialog [role=alert]")?.textContent;
