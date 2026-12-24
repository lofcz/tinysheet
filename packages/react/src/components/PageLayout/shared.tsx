import React, { useCallback, useContext, useState } from "react";
import { Context, pageLayoutLocale } from "@lofcz/tinysheet-core";
import WorkbookContext from "../../context";
import { WorkbookStoreContext } from "../../context/store";

/** Page layout strings of the workbook's language. */
export function usePageLayoutText() {
  const { context } = useContext(WorkbookContext);
  return pageLayoutLocale(context);
}

/**
 * The latest plain (untracked) workbook context, for work that reads a lot
 * of it (pagination, rendering pages) without subscribing to all of it.
 */
export function useRawContext(): () => Context {
  const store = useContext(WorkbookStoreContext);
  const { context } = useContext(WorkbookContext);
  return useCallback(
    () => (store ? store.getState() : context),
    [store, context]
  );
}

/**
 * A number field that can be emptied and typed anew: what is typed stays
 * until the field is left, `onChange` gets the numbers in it (`onEmpty`
 * says that there is none any more).
 */
export const NumberField: React.FC<
  Omit<
    React.InputHTMLAttributes<HTMLInputElement>,
    "value" | "onChange" | "onBlur"
  > & {
    value: number | string;
    onChange: (value: number) => void;
    onEmpty?: () => void;
  }
> = ({ value, onChange, onEmpty, ...rest }) => {
  const [typed, setTyped] = useState<string | null>(null);
  return (
    <input
      type="number"
      {...rest}
      value={typed ?? value}
      onChange={(e) => {
        const text = e.target.value;
        setTyped(text);
        const number = text.trim() === "" ? NaN : Number(text);
        if (Number.isFinite(number)) onChange(number);
        else if (text.trim() === "") onEmpty?.();
      }}
      onBlur={() => setTyped(null)}
    />
  );
};

export function formatText(text: string, values: Record<string, unknown>) {
  return text.replace(/\{(\w+)\}/g, (m, k) =>
    k in values ? String(values[k]) : m
  );
}
