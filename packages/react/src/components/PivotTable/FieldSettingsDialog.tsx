import React, { useContext, useId, useMemo, useState } from "react";
import {
  DATE_PERIODS,
  dataToolsLocale,
  findPivotTable,
  PIVOT_AGGREGATES,
  PIVOT_DATE_GROUPS,
  pivotDateGroupPatch,
  pivotFieldItems,
  pivotFieldList,
  pivotLocale,
  pivotValueCaption,
} from "@lofcz/tinysheet-core";
import type {
  PivotAggregate,
  PivotDateFilter,
  PivotDateGroup,
  PivotFieldSettings,
  PivotGroupRange,
  PivotLabelFilter,
  PivotPatch,
  PivotShowAs,
  PivotTable,
  PivotValueField,
  PivotValueFilter,
} from "@lofcz/tinysheet-core";
import WorkbookContext from "../../context";
import { useDialog } from "../../hooks/useDialog";
import { PivotButton, PivotCheck } from "./CreatePivotDialog";
import { usePivotUpdate } from "./usePivotUpdate";
import { DialogShell } from "../ui";

const SHOW_AS: PivotShowAs[] = [
  "normal",
  "percentOfGrandTotal",
  "percentOfColumnTotal",
  "percentOfRowTotal",
  "percentOf",
  "percentOfParentRow",
  "percentOfParentColumn",
  "percentOfParent",
  "difference",
  "percentDifference",
  "runningTotal",
  "percentOfRunningTotal",
  "rankAscending",
  "rankDescending",
  "index",
];

/** Calculations compared with an item of a base field. */
const WITH_BASE_ITEM: PivotShowAs[] = [
  "percentOf",
  "difference",
  "percentDifference",
];

/** Calculations along the items of a base field. */
const WITH_BASE_FIELD: PivotShowAs[] = [
  ...WITH_BASE_ITEM,
  "percentOfParent",
  "runningTotal",
  "percentOfRunningTotal",
  "rankAscending",
  "rankDescending",
];

const NUMBER_FORMATS = [
  "General",
  "0",
  "0.00",
  "#,##0",
  "#,##0.00",
  "0%",
  "0.00%",
  "$#,##0.00",
];

/** Value Field Settings: name, summarize by, show values as, format. */
export const ValueFieldSettingsDialog: React.FC<{
  sheetId: string;
  pivotId: string;
  index: number;
}> = ({ sheetId, pivotId, index }) => {
  const { context } = useContext(WorkbookContext);
  const { hideDialog } = useDialog();
  const apply = usePivotUpdate();
  const t = pivotLocale(context);
  const uid = useId();
  const pivot = findPivotTable(context, sheetId, pivotId);
  const current = pivot?.values[index];
  const [draft, setDraft] = useState<PivotValueField | undefined>(current);
  const axisFields = useMemo(
    () => (pivot ? [...pivot.rows, ...pivot.columns] : []),
    [pivot]
  );
  if (!pivot || !current || !draft) return null;
  const caption = pivotValueCaption(context, { ...draft, name: undefined });
  // the base field may have left the axes since
  const baseField = axisFields.includes(draft.baseField ?? "")
    ? draft.baseField
    : axisFields[0];
  const baseItems =
    baseField != null ? pivotFieldItems(context, pivot, baseField) : [];
  const fieldNames = new Map(
    pivotFieldList(context, pivot).map((f) => [f.id, f.name])
  );
  const set = (patch: Partial<PivotValueField>) =>
    setDraft((d) => ({ ...d!, ...patch }));
  const needsBase = WITH_BASE_FIELD.includes(draft.showAs ?? "normal");
  const needsItem = WITH_BASE_ITEM.includes(draft.showAs ?? "normal");
  const ok = () => {
    const values = [...pivot.values];
    const next: PivotValueField = { ...draft };
    if (!next.name || next.name === caption) delete next.name;
    if (next.showAs === "normal") delete next.showAs;
    if (needsBase) next.baseField = baseField;
    else delete next.baseField;
    if (!needsItem) delete next.baseItem;
    if (next.numberFormat === "General") delete next.numberFormat;
    values[index] = next;
    if (apply(sheetId, pivotId, { values })) hideDialog();
  };
  return (
    <DialogShell
      title={t.valueFieldSettings.replace("…", "")}
      className="fortune-pivot-dialog"
      data-testid="pivot-value-settings"
      footer={
        <>
          <PivotButton onClick={hideDialog}>{t.cancel}</PivotButton>
          <PivotButton primary onClick={ok}>
            {t.ok}
          </PivotButton>
        </>
      }
    >
      <div className="fortune-pivot-dialog-muted">{draft.field}</div>
      <label className="fortune-pivot-dialog-field" htmlFor={`${uid}-name`}>
        <span>{t.customName}</span>
        <input
          id={`${uid}-name`}
          type="text"
          value={draft.name ?? caption}
          onChange={(e) => set({ name: e.target.value })}
        />
      </label>
      <label className="fortune-pivot-dialog-field" htmlFor={`${uid}-agg`}>
        <span>{t.summarizeBy}</span>
        <select
          id={`${uid}-agg`}
          size={6}
          value={draft.aggregate}
          onChange={(e) => {
            const aggregate = e.target.value as PivotAggregate;
            // a default caption follows the function
            setDraft((d) => {
              const auto =
                !d!.name ||
                d!.name ===
                  pivotValueCaption(context, { ...d!, name: undefined });
              return { ...d!, aggregate, name: auto ? undefined : d!.name };
            });
          }}
        >
          {PIVOT_AGGREGATES.map((a) => (
            <option key={a} value={a}>
              {t.aggregates[a]}
            </option>
          ))}
        </select>
      </label>
      <label className="fortune-pivot-dialog-field" htmlFor={`${uid}-show`}>
        <span>{t.showValuesAs}</span>
        <select
          id={`${uid}-show`}
          value={draft.showAs ?? "normal"}
          onChange={(e) => {
            const showAs = e.target.value as PivotShowAs;
            set({ showAs });
          }}
        >
          {SHOW_AS.map((s) => (
            <option key={s} value={s}>
              {t.showAs[s]}
            </option>
          ))}
        </select>
      </label>
      {needsBase && (
        <div className="fortune-pivot-dialog-inline">
          <label className="fortune-pivot-dialog-field" htmlFor={`${uid}-bf`}>
            <span>{t.baseField}</span>
            <select
              id={`${uid}-bf`}
              value={baseField ?? ""}
              onChange={(e) =>
                set({ baseField: e.target.value, baseItem: undefined })
              }
            >
              {axisFields.map((f) => (
                <option key={f} value={f}>
                  {fieldNames.get(f) ?? f}
                </option>
              ))}
            </select>
          </label>
          {needsItem && (
            <label className="fortune-pivot-dialog-field" htmlFor={`${uid}-bi`}>
              <span>{t.baseItem}</span>
              <select
                id={`${uid}-bi`}
                value={draft.baseItem ?? "(previous)"}
                onChange={(e) => set({ baseItem: e.target.value })}
              >
                <option value="(previous)">{t.previousItem}</option>
                <option value="(next)">{t.nextItem}</option>
                {baseItems.map((it) => (
                  <option key={it.key} value={it.label}>
                    {it.label}
                  </option>
                ))}
              </select>
            </label>
          )}
        </div>
      )}
      <label className="fortune-pivot-dialog-field" htmlFor={`${uid}-fmt`}>
        <span>{t.numberFormat}</span>
        <input
          id={`${uid}-fmt`}
          type="text"
          list={`${uid}-fmts`}
          value={draft.numberFormat ?? "General"}
          onChange={(e) => set({ numberFormat: e.target.value })}
        />
        <datalist id={`${uid}-fmts`}>
          {NUMBER_FORMATS.map((f) => (
            <option key={f} value={f} aria-label={f} />
          ))}
        </datalist>
      </label>
    </DialogShell>
  );
};

const LABEL_OPS: PivotLabelFilter["op"][] = [
  "equals",
  "notEquals",
  "beginsWith",
  "notBeginsWith",
  "endsWith",
  "notEndsWith",
  "contains",
  "notContains",
  "greaterThan",
  "greaterOrEqual",
  "lessThan",
  "lessOrEqual",
  "between",
  "notBetween",
];

const VALUE_OPS: PivotValueFilter["op"][] = [
  "equals",
  "notEquals",
  "greaterThan",
  "greaterOrEqual",
  "lessThan",
  "lessOrEqual",
  "between",
  "notBetween",
  "top",
  "bottom",
];

const DATE_OPS = [
  "equals",
  "notEquals",
  "before",
  "beforeOrEqual",
  "after",
  "afterOrEqual",
  "between",
  "notBetween",
] as const;

const isRange = (op: string | undefined) =>
  op === "between" || op === "notBetween";

const DAY = 86400000;

/** Q1 to Q4 and M1 to M12 are the periods of every year. */
const PERIODS = [
  ...DATE_PERIODS,
  ...[1, 2, 3, 4].map((n) => `Q${n}`),
  ...Array.from({ length: 12 }, (_x, i) => `M${i + 1}`),
];

/** Date serial number <-> the value of a date input. */
const dateInput = (serial: number | undefined) =>
  serial == null
    ? ""
    : new Date((Math.floor(serial) - 25569) * DAY).toISOString().slice(0, 10);
const dateSerial = (text: string) =>
  text ? Date.parse(`${text}T00:00:00Z`) / DAY + 25569 : undefined;

/** The unchecked items of a field: only those it still has. */
export function hiddenItemsOf(
  pivot: PivotTable | null,
  field: string,
  items: { key: string }[]
) {
  const filter = pivot?.filters.find((f) => f.field === field);
  const { selected } = filter ?? {};
  const hidden = new Set(
    filter ? undefined : (pivot?.fields?.[field]?.hiddenItems ?? [])
  );
  return new Set(
    items
      .map((i) => i.key)
      .filter((k) => (selected ? !selected.includes(k) : hidden.has(k)))
  );
}

const today = () => {
  const now = new Date();
  return new Date(Date.UTC(now.getFullYear(), now.getMonth(), now.getDate()))
    .toISOString()
    .slice(0, 10);
};

type SortChoice = "asc" | "desc" | "none" | "value" | "manual";

const SORTS: SortChoice[] = ["asc", "desc", "none", "manual"];

/**
 * Field Settings of a Rows / Columns / Filters field: sorting, subtotals,
 * the items shown, label, date and value filters and grouping.
 */
export const FieldSettingsDialog: React.FC<{
  sheetId: string;
  pivotId: string;
  field: string;
}> = ({ sheetId, pivotId, field }) => {
  const { context } = useContext(WorkbookContext);
  const { hideDialog } = useDialog();
  const apply = usePivotUpdate();
  const t = pivotLocale(context);
  const uid = useId();
  const pivot = findPivotTable(context, sheetId, pivotId);
  const settings: PivotFieldSettings = pivot?.fields?.[field] ?? {};
  const items = useMemo(
    () => (pivot ? pivotFieldItems(context, pivot, field) : []),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [pivotId, field]
  );
  const info = useMemo(
    () =>
      (pivot ? pivotFieldList(context, pivot) : []).find((f) => f.id === field),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [pivotId, field]
  );
  const filterIndex = pivot?.filters.findIndex((f) => f.field === field) ?? -1;
  const [hidden, setHidden] = useState(() =>
    hiddenItemsOf(pivot, field, items)
  );
  const [sort, setSort] = useState<SortChoice>(() => {
    if (settings.sortByValue != null) return "value";
    return settings.sort ?? (settings.itemOrder ? "manual" : "asc");
  });
  const [sortDesc, setSortDesc] = useState(settings.sort === "desc");
  const [sortValue, setSortValue] = useState(settings.sortByValue ?? 0);
  const [subtotal, setSubtotal] = useState(settings.subtotal !== false);
  const [labelFilter, setLabelFilter] = useState<PivotLabelFilter | null>(
    settings.labelFilter ?? null
  );
  const [valueFilter, setValueFilter] = useState<PivotValueFilter | null>(
    settings.valueFilter ?? null
  );
  const [dateFilter, setDateFilter] = useState<PivotDateFilter | null>(
    settings.dateFilter ?? null
  );
  const [groups, setGroups] = useState<PivotDateGroup[]>(
    settings.dateGroups ?? []
  );
  const [range, setRange] = useState<PivotGroupRange | null>(
    settings.groupRange ?? null
  );
  if (!pivot) return null;
  const { periods: names, quarter, months } = dataToolsLocale(context).filter;
  const periodName = (period: string) => {
    const n = Number(period.slice(1));
    if (/^Q\d$/.test(period)) return quarter.replace("{n}", String(n));
    if (/^M\d+$/.test(period)) return months[n - 1];
    return names[period as keyof typeof names];
  };
  const isFilterField = filterIndex >= 0;
  const isSource = !field.includes("|");
  const canGroup = !!info?.isDate && isSource;
  const canGroupNumbers = !!info?.isNumeric && !canGroup && isSource;
  // only groups of days can have more than one of them
  const byDays = groups.length === 1 && groups[0] === "days";

  const nothingChecked = items.length > 0 && hidden.size === items.length;

  const ok = () => {
    if (nothingChecked) return;
    const next: PivotFieldSettings = { ...settings };
    if (!isFilterField) {
      next.hiddenItems = hidden.size ? [...hidden] : undefined;
    }
    if (sort === "value") {
      next.sortByValue = sortValue;
      next.sort = sortDesc ? "desc" : "asc";
    } else {
      next.sortByValue = undefined;
      next.sort = sort === "desc" || sort === "none" ? sort : undefined;
    }
    if (sort !== "manual") next.itemOrder = undefined;
    next.subtotal = subtotal ? undefined : false;
    next.labelFilter = labelFilter ?? undefined;
    next.valueFilter = valueFilter ?? undefined;
    next.dateFilter = dateFilter ?? undefined;
    (Object.keys(next) as (keyof PivotFieldSettings)[]).forEach((k) => {
      if (next[k] === undefined) delete next[k];
    });
    const fields = { ...(pivot.fields ?? {}), [field]: next };
    const bounds = Object.fromEntries(
      Object.entries(range ?? {}).filter(
        ([key, v]) => v != null && (key !== "by" || !canGroup || byDays)
      )
    ) as PivotGroupRange;
    const own = canGroupNumbers ? range : groups.length > 0;
    const groupRange =
      own && (canGroupNumbers || Object.keys(bounds).length)
        ? bounds
        : undefined;
    const regroup =
      (canGroup || canGroupNumbers) &&
      (JSON.stringify([...(settings.dateGroups ?? [])].sort()) !==
        JSON.stringify([...groups].sort()) ||
        JSON.stringify(settings.groupRange) !== JSON.stringify(groupRange));
    const patch: PivotPatch = regroup
      ? pivotDateGroupPatch(
          { ...pivot, fields },
          field,
          groups,
          // no bounds of its own any more: they follow the data
          groupRange ?? (groups.length ? {} : undefined)
        )
      : { fields };
    if (isFilterField) {
      patch.filters = (patch.filters ?? pivot.filters).map((f) =>
        f.field === field
          ? {
              ...f,
              selected:
                hidden.size && !regroup
                  ? items.map((i) => i.key).filter((k) => !hidden.has(k))
                  : undefined,
            }
          : f
      );
    }
    if (apply(sheetId, pivotId, patch)) hideDialog();
  };

  const allChecked = hidden.size === 0;
  return (
    <DialogShell
      title={t.fieldSettings.replace("…", "")}
      className="fortune-pivot-dialog fortune-pivot-field-dialog"
      data-testid="pivot-field-settings"
      footer={
        <>
          <PivotButton onClick={hideDialog}>{t.cancel}</PivotButton>
          <PivotButton primary onClick={ok}>
            {t.ok}
          </PivotButton>
        </>
      }
    >
      <div className="fortune-pivot-dialog-muted">{info?.name ?? field}</div>
      <div className="fortune-pivot-dialog-cols">
        <div>
          <div className="fortune-pivot-dialog-subtitle">{t.sortBy}</div>
          {SORTS.filter((s) => s !== "manual" || settings.itemOrder).map(
            (s) => (
              <PivotCheck
                key={s}
                type="radio"
                name={`${uid}-sort`}
                checked={sort === s}
                onChange={() => setSort(s)}
                label={
                  <>
                    {s === "asc" && t.sortAsc}
                    {s === "desc" && t.sortDesc}
                    {s === "none" && t.sortNone}
                    {s === "manual" && t.sortManual}
                  </>
                }
              />
            )
          )}
          {pivot.values.length > 0 && (
            <div className="fortune-pivot-dialog-inline">
              <PivotCheck
                type="radio"
                name={`${uid}-sort`}
                checked={sort === "value"}
                onChange={() => setSort("value")}
                label={t.sortByValue}
              />
              <select
                aria-label={t.sortByValue}
                value={sortValue}
                disabled={sort !== "value"}
                onChange={(e) => setSortValue(Number(e.target.value))}
              >
                {pivot.values.map((v, i) => (
                  // eslint-disable-next-line react/no-array-index-key
                  <option key={i} value={i}>
                    {pivotValueCaption(context, v)}
                  </option>
                ))}
              </select>
              <PivotCheck
                type="checkbox"
                checked={sortDesc}
                disabled={sort !== "value"}
                onChange={(e) => setSortDesc(e.target.checked)}
                label={t.descending}
              />
            </div>
          )}
          {!isFilterField && (
            <PivotCheck
              type="checkbox"
              checked={subtotal}
              onChange={(e) => setSubtotal(e.target.checked)}
              label={t.subtotals}
            />
          )}
          {canGroup && (
            <>
              <div className="fortune-pivot-dialog-subtitle">
                {t.groupTitle}
              </div>
              <div className="fortune-pivot-dialog-inline">
                {PIVOT_DATE_GROUPS.map((g) => (
                  <PivotCheck
                    key={g}
                    type="checkbox"
                    checked={groups.includes(g)}
                    onChange={(e) =>
                      setGroups((list) =>
                        e.target.checked
                          ? [...list, g]
                          : list.filter((x) => x !== g)
                      )
                    }
                    label={t.dateGroups[g]}
                  />
                ))}
              </div>
              {groups.length > 0 && (
                <div className="fortune-pivot-dialog-inline">
                  {(["start", "end"] as const).map((key) => (
                    <label key={key} htmlFor={`${uid}-${key}`}>
                      {key === "start" ? t.groupStart : t.groupEnd}{" "}
                      <input
                        id={`${uid}-${key}`}
                        type="date"
                        value={dateInput(range?.[key])}
                        onChange={(e) =>
                          setRange({
                            ...range,
                            [key]: dateSerial(e.target.value),
                          })
                        }
                      />
                    </label>
                  ))}
                  {byDays && (
                    <label htmlFor={`${uid}-days`}>
                      {t.groupDays}{" "}
                      <input
                        id={`${uid}-days`}
                        type="number"
                        min={1}
                        value={range?.by ?? 1}
                        onChange={(e) =>
                          setRange({
                            ...range,
                            by: Math.max(1, Math.trunc(Number(e.target.value))),
                          })
                        }
                      />
                    </label>
                  )}
                </div>
              )}
            </>
          )}
          {canGroupNumbers && (
            <>
              <PivotCheck
                type="checkbox"
                checked={!!range}
                onChange={(e) => setRange(e.target.checked ? { by: 10 } : null)}
                label={t.groupTitle}
              />
              {range && (
                <div className="fortune-pivot-dialog-inline">
                  {(["start", "end", "by"] as const).map((key) => (
                    <label key={key} htmlFor={`${uid}-${key}`}>
                      {
                        {
                          start: t.groupStart,
                          end: t.groupEnd,
                          by: t.groupSize,
                        }[key]
                      }{" "}
                      <input
                        id={`${uid}-${key}`}
                        type="number"
                        value={range[key] ?? ""}
                        onChange={(e) =>
                          setRange({
                            ...range,
                            [key]:
                              e.target.value === ""
                                ? undefined
                                : Number(e.target.value),
                          })
                        }
                      />
                    </label>
                  ))}
                </div>
              )}
            </>
          )}
        </div>
        <div>
          <div className="fortune-pivot-dialog-subtitle">{t.labelFilter}</div>
          <div className="fortune-pivot-dialog-inline">
            <select
              aria-label={t.labelFilter}
              value={labelFilter?.op ?? ""}
              onChange={(e) =>
                setLabelFilter(
                  e.target.value
                    ? {
                        op: e.target.value as PivotLabelFilter["op"],
                        value: labelFilter?.value ?? "",
                        value2: labelFilter?.value2,
                      }
                    : null
                )
              }
            >
              <option value="">—</option>
              {LABEL_OPS.map((op) => (
                <option key={op} value={op}>
                  {t.labelOps[op]}
                </option>
              ))}
            </select>
            {labelFilter && (
              <input
                type="text"
                aria-label={t.labelOps[labelFilter.op]}
                value={labelFilter.value}
                onChange={(e) =>
                  setLabelFilter({ ...labelFilter, value: e.target.value })
                }
              />
            )}
            {isRange(labelFilter?.op) && labelFilter && (
              <input
                type="text"
                aria-label={t.and}
                value={labelFilter.value2 ?? ""}
                onChange={(e) =>
                  setLabelFilter({ ...labelFilter, value2: e.target.value })
                }
              />
            )}
          </div>
          {(info?.isDate || dateFilter) && !isFilterField && (
            <>
              <div className="fortune-pivot-dialog-subtitle">
                {t.dateFilter}
              </div>
              <div className="fortune-pivot-dialog-inline">
                <select
                  aria-label={t.dateFilter}
                  value={dateFilter?.period ?? dateFilter?.op ?? ""}
                  onChange={(e) => {
                    const op = DATE_OPS.find((x) => x === e.target.value);
                    if (op) {
                      const day = dateFilter?.value ?? dateSerial(today())!;
                      setDateFilter({
                        op,
                        value: day,
                        ...(isRange(op)
                          ? { value2: dateFilter?.value2 ?? day }
                          : {}),
                      });
                    } else {
                      setDateFilter(
                        e.target.value
                          ? { op: "period", period: e.target.value }
                          : null
                      );
                    }
                  }}
                >
                  <option value="">—</option>
                  {DATE_OPS.map((op) => (
                    <option key={op} value={op}>
                      {t.dateOps[op]}
                    </option>
                  ))}
                  {PERIODS.map((period) => (
                    <option key={period} value={period}>
                      {periodName(period)}
                    </option>
                  ))}
                </select>
                {dateFilter && dateFilter.op !== "period" && (
                  <input
                    type="date"
                    aria-label={t.dateOps[dateFilter.op]}
                    value={dateInput(dateFilter.value)}
                    onChange={(e) =>
                      setDateFilter({
                        ...dateFilter,
                        value: dateSerial(e.target.value),
                      })
                    }
                  />
                )}
                {dateFilter && isRange(dateFilter.op) && (
                  <input
                    type="date"
                    aria-label={t.and}
                    value={dateInput(dateFilter.value2)}
                    onChange={(e) =>
                      setDateFilter({
                        ...dateFilter,
                        value2: dateSerial(e.target.value),
                      })
                    }
                  />
                )}
              </div>
            </>
          )}
          {pivot.values.length > 0 && (
            <>
              <div className="fortune-pivot-dialog-subtitle">
                {t.valueFilter}
              </div>
              <div className="fortune-pivot-dialog-inline">
                <select
                  aria-label={t.valueFilter}
                  value={valueFilter?.op ?? ""}
                  onChange={(e) =>
                    setValueFilter(
                      e.target.value
                        ? {
                            op: e.target.value as PivotValueFilter["op"],
                            valueIndex: valueFilter?.valueIndex ?? 0,
                            value: valueFilter?.value ?? 10,
                            value2: valueFilter?.value2,
                          }
                        : null
                    )
                  }
                >
                  <option value="">—</option>
                  {VALUE_OPS.map((op) => (
                    <option key={op} value={op}>
                      {t.valueOps[op]}
                    </option>
                  ))}
                </select>
                {valueFilter && (
                  <>
                    <select
                      aria-label={t.values}
                      value={valueFilter.valueIndex}
                      onChange={(e) =>
                        setValueFilter({
                          ...valueFilter,
                          valueIndex: Number(e.target.value),
                        })
                      }
                    >
                      {pivot.values.map((v, i) => (
                        // eslint-disable-next-line react/no-array-index-key
                        <option key={i} value={i}>
                          {pivotValueCaption(context, v)}
                        </option>
                      ))}
                    </select>
                    <input
                      type="number"
                      aria-label={t.valueOps[valueFilter.op]}
                      value={valueFilter.value}
                      onChange={(e) =>
                        setValueFilter({
                          ...valueFilter,
                          value: Number(e.target.value),
                        })
                      }
                    />
                  </>
                )}
                {(valueFilter?.op === "top" ||
                  valueFilter?.op === "bottom") && (
                  <select
                    aria-label={t.topUnit}
                    value={valueFilter.unit ?? "items"}
                    onChange={(e) =>
                      setValueFilter({
                        ...valueFilter,
                        unit: e.target.value as PivotValueFilter["unit"],
                      })
                    }
                  >
                    {(["items", "percent", "sum"] as const).map((unit) => (
                      <option key={unit} value={unit}>
                        {t.topUnits[unit]}
                      </option>
                    ))}
                  </select>
                )}
                {isRange(valueFilter?.op) && valueFilter && (
                  <input
                    type="number"
                    aria-label={t.and}
                    value={valueFilter.value2 ?? 0}
                    onChange={(e) =>
                      setValueFilter({
                        ...valueFilter,
                        value2: Number(e.target.value),
                      })
                    }
                  />
                )}
              </div>
            </>
          )}
          <div className="fortune-pivot-dialog-subtitle">{t.showItems}</div>
          <div
            className="fortune-pivot-items"
            role="group"
            aria-label={t.showItems}
          >
            <PivotCheck
              type="checkbox"
              checked={allChecked}
              onChange={(e) =>
                setHidden(
                  e.target.checked
                    ? new Set()
                    : new Set(items.map((i) => i.key))
                )
              }
              label={t.selectAll}
            />
            {items.map((it) => (
              <PivotCheck
                key={it.key}
                type="checkbox"
                checked={!hidden.has(it.key)}
                onChange={(e) =>
                  setHidden((set) => {
                    const next = new Set(set);
                    if (e.target.checked) next.delete(it.key);
                    else next.add(it.key);
                    return next;
                  })
                }
                label={it.label}
              />
            ))}
          </div>
        </div>
      </div>
    </DialogShell>
  );
};
