import { textLiteral, toExcelFormula } from "../common/formulaText";
import { numberFormatConvert } from "./ExcelConvert";
import type { XlsxPostProcessInfo } from "./postProcess";
import { isWritableFormula } from "./writableFormula";
import {
  cfFormulaCell,
  formatSqref,
  normalizeRule,
  parseCFColor,
  formatCFRange,
} from "@lofcz/tinysheet-core";
import type {
  CFRule,
  CFStyle,
  CFValueObject,
  SingleRange,
} from "@lofcz/tinysheet-core";

/*
 * Conditional formatting to xlsx (through ts-xlsx's addConditionalFormatting).
 *
 * TinySheet stores rules in ascending priority (the last one wins); Excel's
 * priority 1 is the highest, so priority = rules.length - index.
 *
 * Editor-specific rule types (not-contains, blanks, errors,
 * duplicate/unique, average with "equal" or standard deviations, explicit
 * date ranges) are written as equivalent formula rules.
 */

function argb(color: string | null | undefined) {
  const rgb = parseCFColor(color ?? "");
  if (!rgb) return undefined;
  return {
    argb: `FF${rgb
      .map((x) => Math.round(x).toString(16).padStart(2, "0"))
      .join("")
      .toUpperCase()}`,
  };
}

/** Workbook differential style (dxf) of a highlight rule. */
export function cfStyleToDxf(format: CFStyle | undefined) {
  const f = format ?? {};
  const style: any = {};
  const font: any = {};
  if (f.textColor) font.color = argb(f.textColor);
  if (f.bold) font.bold = true;
  if (f.italic) font.italic = true;
  if (f.strikethrough) font.strike = true;
  if (f.underline) font.underline = true;
  if (Object.keys(font).length) style.font = font;
  const color = argb(f.cellColor);
  if (color) {
    style.fill = {
      type: "pattern",
      pattern: "solid",
      bgColor: color,
      fgColor: color,
    };
  }
  if (f.borderColor) {
    const side = { style: "thin", color: argb(f.borderColor) };
    style.border = { top: side, left: side, bottom: side, right: side };
  }
  const numFmt = f.numberFormat && numberFormatConvert(f.numberFormat);
  if (numFmt) style.numFmt = numFmt;
  return style;
}

function topLeftA1(ranges: SingleRange[]) {
  const { r, c } = cfFormulaCell(ranges);
  return formatCFRange({ row: [r, r], column: [c, c] });
}

function absRange(range: SingleRange) {
  return formatCFRange(range).replace(/([A-Z]+)(\d+)/g, "$$$1$$$2");
}

/** An operand as a formula: numbers stay, text is quoted, "=..." is kept. */
function operandFormula(v: any): string {
  if (typeof v === "number" || typeof v === "boolean") {
    return `${v}`.toUpperCase();
  }
  const s = `${v ?? ""}`;
  if (s.trim().startsWith("=")) return toExcelFormula(s).formula;
  if (s.trim() !== "" && !Number.isNaN(Number(s))) return s.trim();
  return textLiteral(s);
}

function quote(text: any) {
  return textLiteral(`${text ?? ""}`);
}

function cfvo(
  vo: CFValueObject | undefined,
  ranges: SingleRange[],
  fallback: string
) {
  const type = vo?.type ?? fallback;
  switch (type) {
    case "autoMin":
      return { type: "autoMin" };
    case "autoMax":
      return { type: "autoMax" };
    case "min":
    case "max":
      return { type };
    case "formula": {
      return {
        type: "formula",
        value: toExcelFormula(`${vo?.value ?? ""}`).formula,
      };
    }
    default: {
      const raw = vo?.value;
      if (typeof raw === "string" && raw.trim().startsWith("=")) {
        return { type: "formula", value: toExcelFormula(raw).formula };
      }
      const value = Number(raw ?? 0);
      return { type, value: Number.isFinite(value) ? value : 0 };
    }
  }
}

const CELL_IS: Record<string, string> = {
  greaterThan: "greaterThan",
  lessThan: "lessThan",
  greaterThanOrEqual: "greaterThanOrEqual",
  lessThanOrEqual: "lessThanOrEqual",
  equal: "equal",
  notEqual: "notEqual",
  between: "between",
  notBetween: "notBetween",
};

const inMonth = (offset: number) => (cell: string) =>
  `AND(MONTH(${cell})=MONTH(EDATE(TODAY(),${offset})),YEAR(${cell})=YEAR(EDATE(TODAY(),${offset})))`;

/** The formula Excel stores with each "dates occurring" rule and requires. */
const TIME_PERIODS: Record<string, (cell: string) => string> = {
  yesterday: (c) => `FLOOR(${c},1)=TODAY()-1`,
  today: (c) => `FLOOR(${c},1)=TODAY()`,
  tomorrow: (c) => `FLOOR(${c},1)=TODAY()+1`,
  last7Days: (c) => `AND(TODAY()-FLOOR(${c},1)<=6,FLOOR(${c},1)<=TODAY())`,
  lastWeek: (c) =>
    `AND(TODAY()-ROUNDDOWN(${c},0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN(${c},0)<(WEEKDAY(TODAY())+7))`,
  thisWeek: (c) =>
    `AND(TODAY()-ROUNDDOWN(${c},0)<=WEEKDAY(TODAY())-1,ROUNDDOWN(${c},0)-TODAY()<=7-WEEKDAY(TODAY()))`,
  nextWeek: (c) =>
    `AND(ROUNDDOWN(${c},0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN(${c},0)-TODAY()<(15-WEEKDAY(TODAY())))`,
  lastMonth: inMonth(-1),
  thisMonth: (c) => `AND(MONTH(${c})=MONTH(TODAY()),YEAR(${c})=YEAR(TODAY()))`,
  nextMonth: inMonth(1),
};

function dateSerialToExcel(text: string) {
  const m = /^\s*(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})\s*$/.exec(text);
  return m ? `DATE(${m[1]},${Number(m[2])},${Number(m[3])})` : null;
}

/** The workbook rule for one TinySheet rule (without priority), or null. */
export function cfRuleToExcel(raw: CFRule): any | null {
  const rule = normalizeRule(raw);
  const ranges = rule.cellrange ?? [];
  if (ranges.length === 0) return null;
  const tl = topLeftA1(ranges);
  const all = ranges.map(absRange).join(",");
  const stopIfTrue = rule.stopIfTrue ? true : undefined;

  if (rule.type === "dataBar" && rule.dataBar) {
    const db = rule.dataBar;
    const same = !!db.sameNegativeColor;
    const axis = {
      automatic: "automatic",
      midpoint: "middle",
      none: "none",
    } as const;
    return {
      type: "dataBar",
      cfvo: [cfvo(db.min, ranges, "autoMin"), cfvo(db.max, ranges, "autoMax")],
      color: argb(db.color),
      gradient: !!db.gradient,
      border: !!(db.border ?? db.gradient),
      borderColor: argb(db.borderColor ?? db.color),
      negativeFillColor: argb(
        same ? db.color : (db.negativeColor ?? "#FF0000")
      ),
      negativeBorderColor: argb(
        same
          ? (db.borderColor ?? db.color)
          : (db.negativeBorderColor ?? db.negativeColor ?? "#FF0000")
      ),
      negativeBarColorSameAsPositive: same,
      negativeBarBorderColorSameAsPositive: same,
      axisColor: argb(db.axisColor ?? "#000000"),
      axisPosition: axis[db.axisPosition ?? "automatic"],
      direction: db.direction ?? "context",
      minLength: db.minLength ?? 0,
      maxLength: db.maxLength ?? 100,
      showValue: db.showValue !== false,
    };
  }
  if (rule.type === "colorGradation" && rule.colorScale) {
    const { stops } = rule.colorScale;
    return {
      type: "colorScale",
      cfvo: stops.map((s, i) =>
        cfvo(s, ranges, i === stops.length - 1 ? "max" : "min")
      ),
      colors: stops.map((s) => argb(s.color)),
    };
  }
  if (rule.type === "icons" && rule.iconSet) {
    const set = rule.iconSet;
    return {
      type: "iconSet",
      iconSet: set.name,
      reverse: !!set.reverse,
      showValue: set.showValue !== false,
      cfvo: [
        { type: "percent", value: 0 },
        ...set.thresholds.map((t) => ({
          ...cfvo(t, ranges, "percent"),
          gte: t.gte !== false,
        })),
      ],
    };
  }

  const style = cfStyleToDxf(rule.format);
  const values = rule.conditionValue ?? [];
  const name = rule.conditionName ?? "";
  const expression = (formula: string) => ({
    type: "expression",
    formulae: [formula],
    style,
    stopIfTrue,
  });

  if (CELL_IS[name]) {
    const formulae = [operandFormula(values[0])];
    if (name === "between" || name === "notBetween") {
      formulae.push(operandFormula(values[1]));
    }
    return {
      type: "cellIs",
      operator: CELL_IS[name],
      formulae,
      style,
      stopIfTrue,
    };
  }
  switch (name) {
    case "textContains":
      return {
        type: "containsText",
        operator: "containsText",
        text: `${values[0] ?? ""}`,
        formulae: [`NOT(ISERROR(SEARCH(${quote(values[0])},${tl})))`],
        style,
        stopIfTrue,
      };
    case "textBeginsWith":
      return {
        type: "beginsWith",
        operator: "beginsWith",
        text: `${values[0] ?? ""}`,
        formulae: [`LEFT(${tl},LEN(${quote(values[0])}))=${quote(values[0])}`],
        style,
        stopIfTrue,
      };
    case "textEndsWith":
      return {
        type: "endsWith",
        operator: "endsWith",
        text: `${values[0] ?? ""}`,
        formulae: [`RIGHT(${tl},LEN(${quote(values[0])}))=${quote(values[0])}`],
        style,
        stopIfTrue,
      };
    case "textNotContains":
      return expression(`ISERROR(SEARCH(${quote(values[0])},${tl}))`);
    case "blanks":
      return expression(`LEN(TRIM(${tl}))=0`);
    case "noBlanks":
      return expression(`LEN(TRIM(${tl}))>0`);
    case "errors":
      return expression(`ISERROR(${tl})`);
    case "noErrors":
      return expression(`NOT(ISERROR(${tl}))`);
    case "occurrenceDate": {
      const period = `${values[0] ?? ""}`;
      if (Object.hasOwn(TIME_PERIODS, period)) {
        return {
          type: "timePeriod",
          timePeriod: period,
          formulae: [TIME_PERIODS[period](tl)],
          style,
          stopIfTrue,
        };
      }
      const parts = period.split(/\s+[-~]\s+|\s*~\s*/);
      const a = dateSerialToExcel(parts[0] ?? "");
      const b = dateSerialToExcel(parts[1] ?? parts[0] ?? "");
      if (!a || !b) return null;
      return expression(
        `AND(INT(${tl})>=MIN(${a},${b}),INT(${tl})<=MAX(${a},${b}))`
      );
    }
    case "duplicateValue": {
      const count = ranges
        .map((r) => `COUNTIF(${absRange(r)},${tl})`)
        .join("+");
      const unique = `${values[0] ?? "0"}` === "1";
      return expression(
        `AND(LEN(TRIM(${tl}))>0,${count}${unique ? "=1" : ">1"})`
      );
    }
    case "top10":
    case "top10_percent":
    case "last10":
    case "last10_percent": {
      const percent = name.endsWith("_percent");
      const rank = Math.round(Number(values[0] ?? 10));
      return {
        type: "top10",
        // Excel's dialog takes 1-1000 items or 1-100 %
        rank: Math.min(Math.max(rank || 10, 1), percent ? 100 : 1000),
        percent,
        bottom: name.startsWith("last"),
        style,
        stopIfTrue,
      };
    }
    case "aboveAverage":
    case "belowAverage": {
      const above = name === "aboveAverage";
      const k = Number(rule.stdDev ?? 0);
      return {
        type: "aboveAverage",
        aboveAverage: above,
        ...(k > 0 && { stdDev: k }),
        ...(rule.equalAverage && k <= 0 && { equalAverage: true }),
        style,
        stopIfTrue,
      };
    }
    case "formula": {
      const f = `${values[0] ?? ""}`.trim();
      if (!f) return null;
      return expression(toExcelFormula(f).formula);
    }
    default:
      return null;
  }
}

/** Add rules directly; ts-xlsx owns both classic and extension records. */
export function setConditionalFormatting(
  table: any,
  worksheet: any,
  post?: XlsxPostProcessInfo
) {
  const rules: CFRule[] = table?.luckysheet_conditionformat_save ?? [];
  rules.forEach((rule, i) => {
    const model = cfRuleToExcel(rule);
    if (!model) return;
    // Excel repairs a file with a rule it cannot read
    const formulas: unknown[] = [
      ...(model.formulae ?? []),
      ...(model.cfvo ?? [])
        .filter((vo: any) => vo.type === "formula")
        .map((vo: any) => vo.value),
    ];
    if (formulas.some((f) => !isWritableFormula(String(f), post))) return;
    worksheet.addConditionalFormatting({
      ref: formatSqref(normalizeRule(rule).cellrange, " "),
      rules: [{ ...model, priority: rules.length - i }],
    });
  });
}
