import { act, fireEvent, waitFor } from "@testing-library/react";
import {
  protectionLocale,
  verifyProtectionPassword,
} from "@lofcz/tinysheet-core";
import { alertText, book, num, open, second, type } from "./dialogHelpers";

const t = protectionLocale({ lang: "en" });

describe("Tab on a protected sheet", () => {
  const form = (authority: any = {}) =>
    open([
      {
        name: "Sheet1",
        id: "s1",
        row: 10,
        column: 6,
        celldata: [
          num(0, 0, 1),
          {
            r: 2,
            c: 1,
            v: { lo: 0, mc: { r: 2, c: 1, rs: 2, cs: 3 } },
          },
          ...[
            [2, 2],
            [2, 3],
            [3, 1],
            [3, 2],
            [3, 3],
          ].map(([r, c]) => ({ r, c, v: { lo: 0, mc: { r: 2, c: 1 } } })),
        ],
        config: {
          merge: { "2_1": { r: 2, c: 1, rs: 2, cs: 3 } },
          authority: { sheet: 1, ...authority },
        },
      },
    ]);

  it("selects the whole merged cell", async () => {
    const view = form();
    act(() =>
      view.ref.current!.setSelection([{ row: [0, 0], column: [0, 0] }])
    );
    view.press("Tab");
    expect(view.ref.current!.getSelection()).toEqual([
      { row: [2, 3], column: [1, 3] },
    ]);
  });

  it("selects no unlocked cell where that is not allowed", () => {
    const view = form({ selectunLockedCells: 0, selectLockedCells: 1 });
    act(() =>
      view.ref.current!.setSelection([{ row: [0, 0], column: [0, 0] }])
    );
    view.press("Tab");
    expect(view.ref.current!.getSelection()).toEqual([
      { row: [0, 0], column: [1, 1] },
    ]);
  });
});

it("Allow Edit Ranges keep passwords stored as plain text", async () => {
  const view = open([
    book({
      config: {
        authority: {
          sheet: 0,
          allowRangeList: [
            {
              name: "One",
              sqref: "$A$1",
              algorithmName: "None",
              password: "secret",
            },
            { name: "Two", sqref: "$B$1" },
          ],
        },
      },
    }),
  ]);
  fireEvent.click(view.command("allow-edit-ranges"));
  fireEvent.click(view.getByText("Two"));
  fireEvent.click(view.getByText(t.modifyRange));
  type(view.getByTestId("range-refers-to"), "=$B$2");
  fireEvent.click(view.getByTestId("protection-ok"));
  fireEvent.click(view.getByTestId("protection-ok"));
  const list = () => view.sheet().config!.authority!.allowRangeList!;
  await waitFor(() => expect(list()[1].sqref).toBe("$B$2"), { timeout: 20000 });
  expect(list()[0].password).toBeUndefined();
  expect(await verifyProtectionPassword(list()[0], "wrong")).toBe(false);
  expect(await verifyProtectionPassword(list()[0], "secret")).toBe(true);
}, 60000);

describe("the dialogs belong to the sheet they were opened on", () => {
  it("Protect Sheet", async () => {
    const view = open([book(), second]);
    fireEvent.click(view.command("protection"));
    act(() => view.ref.current!.activateSheet({ id: "s2" }));
    fireEvent.click(view.getByTestId("protection-ok"));
    expect(view.sheet("s2").config?.authority?.sheet).toBeUndefined();
    expect(view.sheet("s1").config?.authority?.sheet).toBe(1);
  });

  it("Allow Edit Ranges", async () => {
    const view = open([
      book({
        config: {
          authority: {
            sheet: 0,
            allowRangeList: [{ name: "One", sqref: "$A$1" }],
          },
        },
      }),
      second,
    ]);
    fireEvent.click(view.command("allow-edit-ranges"));
    fireEvent.click(
      view.getByText(t.deleteRange, { selector: ".ts-dialog *" })
    );
    act(() => view.ref.current!.activateSheet({ id: "s2" }));
    fireEvent.click(view.getByTestId("protection-ok"));
    await waitFor(() =>
      expect(view.sheet("s1").config?.authority?.allowRangeList).toBeUndefined()
    );
  });
});

it("Allow Edit Ranges refuse references to another sheet", () => {
  const view = open([book(), second]);
  fireEvent.click(view.command("allow-edit-ranges"));
  fireEvent.click(view.getByText(t.newRange));
  const refersTo = view.getByTestId("range-refers-to");
  type(refersTo, "=Sheet2!$A$1:$B$5");
  fireEvent.click(view.getByTestId("protection-ok"));
  expect(alertText()).toBe(t.invalidReference);
  type(refersTo, "=sheet1!$A$1:$B$5");
  fireEvent.click(view.getByTestId("protection-ok"));
  expect(view.getByText("$A$1:$B$5")).toBeTruthy();
});
