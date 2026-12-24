import { fireEvent, render } from "@testing-library/react";
import React from "react";
import {
  defaultContext,
  setNumberSeparators,
  type CFRule,
} from "@lofcz/tinysheet-core";
import WorkbookContext from "../src/context";
import RuleEditor from "../src/components/ConditionFormat/RuleEditor";
import { describeRule } from "../src/components/ConditionFormat/previews";

jest.mock("../src/components/ui", () => {
  const actual = jest.requireActual("../src/components/ui");
  return {
    ...actual,
    DialogShell: ({ children, footer }: any) => (
      <div>
        {children}
        {footer}
      </div>
    ),
  };
});

const text = new Proxy({} as Record<string, string>, {
  get: (_target, key) => String(key),
});
const cellrange = [{ row: [0, 4], column: [0, 0] }] as any;

function edit(rule: CFRule) {
  const onOk = jest.fn();
  const view = render(
    <WorkbookContext.Provider
      value={{ context: { ...defaultContext({} as any), lang: "en" } } as any}
    >
      <RuleEditor
        rule={rule}
        isNew={false}
        text={text}
        buttons={{ confirm: "OK", cancel: "Cancel" }}
        onOk={onOk}
        onCancel={() => {}}
      />
    </WorkbookContext.Provider>
  );
  const type = (input: HTMLElement, value: string) =>
    fireEvent.change(input, { target: { value } });
  const ok = () => fireEvent.click(view.getByText("OK"));
  return { ...view, onOk, type, ok };
}

const between = (conditionValue: any[]): CFRule => ({
  type: "default",
  conditionName: "between",
  conditionValue,
  cellrange,
  format: { cellColor: "#FFC7CE" },
});

beforeEach(() => setNumberSeparators({ decimal: ",", group: "\u00a0" }));
afterEach(() => setNumberSeparators());

test("operands are typed and shown with the decimal comma", () => {
  const view = edit(between(["1.5", 7]));
  const [low, high] = view.getAllByLabelText("valueLabel");
  expect((low as HTMLInputElement).value).toBe("1,5");
  view.type(high, "2,25");
  view.ok();
  const rule = view.onOk.mock.calls[0][0];
  expect(rule.conditionValue).toEqual([1.5, 2.25]);
  expect(describeRule(rule, text)).toContain("1,5 andLabel 2,25");
});

test("a typed date is its serial number, a formula stays", () => {
  const view = edit(between([1, 2]));
  const [low, high] = view.getAllByLabelText("valueLabel");
  view.type(low, "24.12.2026");
  view.type(high, "=B1");
  view.ok();
  expect(view.onOk.mock.calls[0][0].conditionValue).toEqual([46380, "=B1"]);
});

test("thresholds can be typed with decimals and must be numbers", () => {
  const view = edit({
    type: "icons",
    cellrange,
    iconSet: {
      name: "3Arrows",
      thresholds: [
        { type: "num", value: 1 },
        { type: "percent", value: 67 },
      ],
    },
  });
  const [, second] = view.getAllByLabelText("valueLabel");
  view.type(second, "0,");
  expect((second as HTMLInputElement).value).toBe("0,");
  view.type(second, "x");
  view.ok();
  expect(view.onOk).not.toHaveBeenCalled();
  view.getByText("enterValue");
  view.type(second, "0,5");
  view.ok();
  expect(
    view.onOk.mock.calls[0][0].iconSet.thresholds.map((t: any) => t.value)
  ).toContain(0.5);
});

test("the number format of a rule is quoted as in Excel, or refused", () => {
  const view = edit(between([1, 2]));
  const code = view.getByLabelText("numberFormatLabel");
  view.type(code, "0 [h");
  view.ok();
  expect(view.onOk).not.toHaveBeenCalled();
  view.getByText("This number format is not valid.");
  view.type(code, "0 Kč");
  view.ok();
  expect(view.onOk.mock.calls[0][0].format.numberFormat).toBe('0 "Kč"');
});
