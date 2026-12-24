import React, { useCallback, useContext, useId, useState } from "react";
import "./index.css";
import { addHighlightRule, locale, readCFInput } from "@lofcz/tinysheet-core";
import type { CFRule, CFStyle } from "@lofcz/tinysheet-core";
import WorkbookContext from "../../context";
import { useDialog } from "../../hooks/useDialog";
import FormatEditor, { FORMAT_PRESETS, readRuleFormat } from "./FormatEditor";
import { CFText, DATE_PERIODS, datePeriodText } from "./previews";
import { Button, DialogShell } from "../ui";

/** Quick rules of the Highlight Cells and Top/Bottom menus. */
export const QUICK_RULES = [
  "greaterThan",
  "lessThan",
  "between",
  "equal",
  "textContains",
  "occurrenceDate",
  "duplicateValue",
  "top10",
  "top10_percent",
  "last10",
  "last10_percent",
  "aboveAverage",
  "belowAverage",
] as const;

function initialValues(type: string): string[] {
  if (type === "between") return ["", ""];
  if (type === "occurrenceDate") return ["yesterday"];
  if (type === "duplicateValue") return ["0"];
  if (type.startsWith("top10") || type.startsWith("last10")) return ["10"];
  if (type === "aboveAverage" || type === "belowAverage") return [];
  return [""];
}

const OPERAND_RULES = ["greaterThan", "lessThan", "equal", "between"];

/** Texts to search for stay as typed. */
function readOperands(type: string, values: string[]) {
  if (type.startsWith("top10") || type.startsWith("last10")) {
    return [Number(values[0])];
  }
  return OPERAND_RULES.includes(type) ? values.map(readCFInput) : values;
}

/**
 * Excel's quick dialog: "Format cells that are GREATER THAN: [value] with
 * [Light Red Fill with Dark Red Text]". The rule applies to the selection.
 */
const ConditionRules: React.FC<{ type: string }> = ({ type }) => {
  const { context, setContext } = useContext(WorkbookContext);
  const { hideDialog } = useDialog();
  const loc = locale(context);
  const text = loc.conditionformat as unknown as CFText;
  const { button } = loc;
  const { invalidFormat } = loc.formatCells;
  const id = useId();
  const [values, setValues] = useState<string[]>(() => initialValues(type));
  const [preset, setPreset] = useState("presetLightRed");
  const [custom, setCustom] = useState<CFStyle>(FORMAT_PRESETS[0].style);
  const [error, setError] = useState("");

  const setValue = (i: number, v: string) => {
    setValues((vs) => vs.map((x, j) => (j === i ? v : x)));
    setError("");
  };

  const confirm = useCallback(() => {
    const isRank = type.startsWith("top10") || type.startsWith("last10");
    if (isRank) {
      const n = Number(values[0]);
      const max = type.endsWith("_percent") ? 100 : 1000;
      if (!Number.isInteger(n) || n < 1 || n > max) {
        setError(text.pleaseEnterInteger);
        return;
      }
    } else if (
      ["greaterThan", "lessThan", "equal", "textContains", "between"].includes(
        type
      ) &&
      values.some((v) => `${v}`.trim() === "")
    ) {
      setError(text.enterValue);
      return;
    }
    const style =
      preset === "custom"
        ? readRuleFormat(custom)
        : FORMAT_PRESETS.find((p) => p.key === preset)!.style;
    if (!style) {
      setError(invalidFormat);
      return;
    }
    setContext((ctx) => {
      addHighlightRule(
        ctx,
        type as CFRule["conditionName"],
        readOperands(type, values),
        style
      );
    });
    hideDialog();
  }, [
    custom,
    hideDialog,
    invalidFormat,
    preset,
    setContext,
    text,
    type,
    values,
  ]);

  const rank = type.startsWith("top10") || type.startsWith("last10");

  return (
    <DialogShell
      title={text[`qt_${type}`]}
      className="fortune-cf-dialog fortune-cf-quick"
      onClose={hideDialog}
      onConfirm={confirm}
      footer={
        <>
          <Button variant="secondary" onClick={hideDialog}>
            {button.cancel}
          </Button>
          <Button variant="primary" onClick={confirm}>
            {button.confirm}
          </Button>
        </>
      }
    >
      <div className="fortune-cf-section-title">{text[`qd_${type}`]}</div>
      <div className="fortune-cf-inline fortune-cf-wrap">
        {(type === "greaterThan" ||
          type === "lessThan" ||
          type === "equal" ||
          type === "textContains") && (
          <input
            className="fortune-cf-input"
            type="text"
            aria-label={text.valueLabel}
            // eslint-disable-next-line jsx-a11y/no-autofocus
            autoFocus
            value={values[0]}
            onChange={(e) => setValue(0, e.target.value)}
          />
        )}
        {type === "between" && (
          <>
            <input
              className="fortune-cf-input"
              type="text"
              aria-label={text.valueLabel}
              // eslint-disable-next-line jsx-a11y/no-autofocus
              autoFocus
              value={values[0]}
              onChange={(e) => setValue(0, e.target.value)}
            />
            <span>{text.andLabel}</span>
            <input
              className="fortune-cf-input"
              type="text"
              aria-label={text.valueLabel}
              value={values[1]}
              onChange={(e) => setValue(1, e.target.value)}
            />
          </>
        )}
        {type === "occurrenceDate" && (
          <select
            className="fortune-cf-select"
            aria-label={text.datesOccurringOpt}
            value={values[0]}
            onChange={(e) => setValue(0, e.target.value)}
          >
            {DATE_PERIODS.map((p) => (
              <option key={p} value={p}>
                {datePeriodText(p, text)}
              </option>
            ))}
          </select>
        )}
        {type === "duplicateValue" && (
          <>
            <select
              className="fortune-cf-select"
              aria-label={text.formatAll}
              value={values[0]}
              onChange={(e) => setValue(0, e.target.value)}
            >
              <option value="0">{text.duplicateValue}</option>
              <option value="1">{text.uniqueValue}</option>
            </select>
            <span>{text.valuesWith}</span>
          </>
        )}
        {rank && (
          <>
            <input
              className="fortune-cf-input fortune-cf-input-narrow"
              type="number"
              min={1}
              aria-label={text.valueLabel}
              value={values[0]}
              onChange={(e) => setValue(0, e.target.value)}
            />
            {type.endsWith("_percent") && <span>%</span>}
          </>
        )}
        {(type === "aboveAverage" || type === "belowAverage") && (
          <span>{text.forSelectedRange}</span>
        )}
        <label htmlFor={`${id}-preset`}>{text.withLabel}</label>
        <select
          id={`${id}-preset`}
          className="fortune-cf-select fortune-cf-select-wide"
          value={preset}
          onChange={(e) => setPreset(e.target.value)}
        >
          {FORMAT_PRESETS.map((p) => (
            <option key={p.key} value={p.key}>
              {text[p.key]}
            </option>
          ))}
          <option value="custom">{text.presetCustom}</option>
        </select>
      </div>
      {preset === "custom" && (
        <FormatEditor value={custom} onChange={setCustom} text={text} />
      )}
      {error && (
        <div className="fortune-cf-error" role="alert">
          {error}
        </div>
      )}
    </DialogShell>
  );
};

export default ConditionRules;
