import _ from "lodash";
import { Context, getFlowdata } from "../context";
import { CellMatrix, Sheet } from "../types";
import { getSheetIndex } from "../utils";
import { getCellValue, getRangeByTxt } from "./cell";
import { getInputSeparators, parseInput } from "./inputParse";
import { checkProtectionFormatCells } from "./protection";
import { computeCFRules, getCFComputeMap } from "./cfEngine";
import type { CFCellResult, CFComputeMap } from "./cfTypes";

export * from "./cfTypes";
export * from "./cfRules";
export * from "./cfManage";
export {
  computeCFMap,
  computeCFRules,
  getCFCells,
  getCFComputeMap,
  withCFCells,
  cfDatePeriod,
  cfCellValue,
  compareCFValues,
  mixCFColors,
  parseCFColor,
  dataBarGeometry,
  cfClock,
} from "./cfEngine";
export type { CFCells } from "./cfEngine";
export {
  compileCFFormula,
  shiftCFFormula,
  evaluateCFFormula,
} from "./cfFormula";
export {
  drawCFDecorations,
  drawCFIcon,
  drawCFDataBar,
  cfTextCell,
} from "./cfDraw";

export function getHistoryRules(fileH: Sheet[]) {
  const historyRules = [];
  for (let h = 0; h < fileH.length; h += 1) {
    historyRules.push({
      sheetIndex: h,
      luckysheet_conditionformat_save: fileH[h].luckysheet_conditionformat_save,
    });
  }
  return historyRules;
}

export function getCurrentRules(fileC: Sheet[]) {
  const currentRules = [];
  for (let c = 0; c < fileC.length; c += 1) {
    currentRules.push({
      sheetIndex: c,
      luckysheet_conditionformat_save: fileC[c].luckysheet_conditionformat_save,
    });
  }
  return currentRules;
}

/**
 * What was typed as the operand of a rule, read as in a cell: "1,5" is a
 * number where the decimal separator is a comma, a date is its serial number.
 */
export function readCFInput(typed: any): any {
  if (typeof typed !== "string") return typed;
  const { type, v } = parseInput(typed);
  return type === "number" || type === "date" ? v : typed;
}

/** An operand as it is typed and shown, with the locale's decimal separator. */
export function cfInputText(value: any): string {
  if (typeof value !== "number") return `${value ?? ""}`;
  return `${value}`.replace(".", getInputSeparators().decimal);
}

/** The selection as plain ranges, not the live objects of the selection. */
function selectedRanges(ctx: Context) {
  return (ctx.luckysheet_select_save ?? []).map(({ row, column }) => ({
    row: [row[0], row[1]],
    column: [column[0], column[1]],
  }));
}

/** What the user typed for a rule: a value, or one cell whose value counts. */
function readConditionValue(ctx: Context, typed: any, conditionformat: any) {
  const ranges = getRangeByTxt(ctx, typed);
  if (ranges.length === 0) {
    if (!_.isNaN(typed) && typed !== "") return { value: typed };
    ctx.warnDialog = conditionformat.conditionValueCanOnly;
    return null;
  }
  const { row, column } = ranges[0] ?? {};
  const flowdata = getFlowdata(ctx);
  if (
    ranges.length > 1 ||
    !flowdata ||
    !row ||
    !column ||
    row[0] !== row[1] ||
    column[0] !== column[1]
  ) {
    ctx.warnDialog = conditionformat.onlySingleCell;
    return null;
  }
  return {
    value: getCellValue(row[0], column[0], flowdata),
    range: { row, column },
  };
}

export function setConditionRules(
  ctx: Context,
  protection: any,
  generalDialog: any,
  conditionformat: any,
  rules: any
) {
  if (!checkProtectionFormatCells(ctx)) {
    return;
  }

  const conditionName = rules.rulesType;

  const conditionRange: any[] = [];

  const conditionValue: any[] = [];

  if (
    conditionName === "greaterThan" ||
    conditionName === "lessThan" ||
    conditionName === "equal" ||
    conditionName === "textContains" ||
    conditionName === "between"
  ) {
    const typed =
      conditionName === "between"
        ? [rules.betweenValue.value1, rules.betweenValue.value2]
        : [rules.rulesValue];
    for (const text of typed) {
      const read = readConditionValue(ctx, text, conditionformat);
      if (!read) return;
      conditionValue.push(
        read.range || conditionName === "textContains"
          ? read.value
          : readCFInput(read.value)
      );
      if (read.range) conditionRange.push(read.range);
    }
  } else if (conditionName === "occurrenceDate") {
    const v = rules.dateValue;
    if (!v) {
      ctx.warnDialog = conditionformat.pleaseSelectADate;
      return;
    }
    conditionValue.push(v);
  } else if (conditionName === "duplicateValue") {
    conditionValue.push(rules.repeatValue);
  } else if (
    conditionName === "top10" ||
    conditionName === "top10_percent" ||
    conditionName === "last10" ||
    conditionName === "last10_percent"
  ) {
    const v = rules.projectValue;
    if (
      parseInt(v, 10).toString() !== `${v}` ||
      parseInt(v, 10) < 1 ||
      parseInt(v, 10) > 1000
    ) {
      ctx.warnDialog = conditionformat.pleaseEnterInteger;
      return;
    }
    conditionValue.push(v);
  } else {
    conditionValue.push(conditionName);
  }
  //  else if (conditionName === "aboveAverage") {
  //   conditionValue.push("aboveAverage");
  // } else if (conditionName === "belowAverage") {
  //   conditionValue.push("belowAverage");
  // }

  let textColor = null;
  if (rules.textColor.check) {
    textColor = rules.textColor.color;
  }

  let cellColor = null;
  if (rules.cellColor.check) {
    cellColor = rules.cellColor.color;
  }

  // const fileH = ctx.luckysheetfile ?? [];
  // const historyRules = getHistoryRules(fileH);

  const rule = {
    type: "default",
    cellrange: selectedRanges(ctx),
    format: {
      textColor,
      cellColor,
    },
    conditionName,
    conditionRange,
    conditionValue,
  };
  const index = getSheetIndex(ctx, ctx.currentSheetId) as number;
  const ruleArr =
    ctx.luckysheetfile[index].luckysheet_conditionformat_save ?? [];
  ruleArr?.push(rule);

  ctx.luckysheetfile[index].luckysheet_conditionformat_save = ruleArr;
  // const fileC = ctx.luckysheetfile ?? [];
  // const currentRules = getCurrentRules(fileC);
}

export function getColorGradation(
  color1: string,
  color2: string,
  value1: number,
  value2: number,
  value: number
) {
  const rgb1 = color1.split(",");
  const r1 = parseInt(rgb1[0].split("(")[1], 10);
  const g1 = parseInt(rgb1[1], 10);
  const b1 = parseInt(rgb1[2].split(")")[0], 10);

  const rgb2 = color2.split(",");
  const r2 = parseInt(rgb2[0].split("(")[1], 10);
  const g2 = parseInt(rgb2[1], 10);
  const b2 = parseInt(rgb2[2].split(")")[0], 10);

  const v12 = value1 - value2;
  const v10 = value1 - value;

  const r = Math.round(r1 - ((r1 - r2) / v12) * v10);
  const g = Math.round(g1 - ((g1 - g2) / v12) * v10);
  const b = Math.round(b1 - ((b1 - b2) / v12) * v10);

  return `rgb(${r}, ${g}, ${b})`;
}

/**
 * Evaluate a list of rules (ascending priority) against a cell matrix.
 * Returns a map from "r_c" to the formatting of that cell; see cfEngine.ts.
 */
export function compute(
  ctx: Context,
  ruleArr: any,
  d: CellMatrix,
  sheetId?: string
): CFComputeMap {
  return computeCFRules(ctx, ruleArr, d, sheetId ?? ctx.currentSheetId);
}

/**
 * Conditional formatting of all cells of the current sheet, cached per
 * recalculation.
 */
export function getComputeMap(ctx: Context): CFComputeMap | null {
  const index = getSheetIndex(ctx, ctx.currentSheetId);
  if (index == null || _.isNil(ctx.luckysheetfile[index]?.data)) return null;
  return getCFComputeMap(ctx, ctx.currentSheetId);
}

export function checkCF(
  r: number,
  c: number,
  /** a map of all cells, or a function (see withCFCells) */
  computeMap: any
): CFCellResult | null {
  if (typeof computeMap === "function") return computeMap(r, c);
  if (!_.isNil(computeMap)) {
    const hit = computeMap[`${r}_${c}`];
    if (hit !== undefined) return hit;
  }
  return null;
}

/**
 * Legacy entry point: "delSheet" clears the sheet's rules; "dataBar",
 * "colorGradation" and "icons" add a rule for the selection using
 * `ctx.conditionRules` colours.
 */
export function updateItem(ctx: Context, type: string) {
  if (!checkProtectionFormatCells(ctx)) {
    return;
  }
  const index = getSheetIndex(ctx, ctx.currentSheetId) as number;
  if (type === "delSheet") {
    ctx.luckysheetfile[index].luckysheet_conditionformat_save = [];
    return;
  }
  const rule = {
    type,
    cellrange: selectedRanges(ctx),
    format: {
      textColor: ctx.conditionRules.textColor,
      cellColor: ctx.conditionRules.cellColor,
    },
  };
  const ruleArr =
    ctx.luckysheetfile[index].luckysheet_conditionformat_save ?? [];
  ruleArr.push(rule);
  ctx.luckysheetfile[index].luckysheet_conditionformat_save = ruleArr;
}

export function CFSplitRange(
  range1: any,
  range2: any,
  range3: any,
  type: string
) {
  let range: any = [];

  const offset_r = range3.row[0] - range2.row[0];
  const offset_c = range3.column[0] - range2.column[0];

  const r1 = range1.row[0];
  const r2 = range1.row[1];
  const c1 = range1.column[0];
  const c2 = range1.column[1];

  if (
    r1 >= range2.row[0] &&
    r2 <= range2.row[1] &&
    c1 >= range2.column[0] &&
    c2 <= range2.column[1]
  ) {
    if (type === "allPart") {
      range = [
        {
          row: [r1 + offset_r, r2 + offset_r],
          column: [c1 + offset_c, c2 + offset_c],
        },
      ];
    } else if (type === "restPart") {
      range = [];
    } else if (type === "operatePart") {
      range = [
        {
          row: [r1 + offset_r, r2 + offset_r],
          column: [c1 + offset_c, c2 + offset_c],
        },
      ];
    }
  } else if (
    r1 >= range2.row[0] &&
    r1 <= range2.row[1] &&
    c1 >= range2.column[0] &&
    c2 <= range2.column[1]
  ) {
    if (type === "allPart") {
      range = [
        { row: [range2.row[1] + 1, r2], column: [c1, c2] },
        {
          row: [r1 + offset_r, range2.row[1] + offset_r],
          column: [c1 + offset_c, c2 + offset_c],
        },
      ];
    } else if (type === "restPart") {
      range = [{ row: [range2.row[1] + 1, r2], column: [c1, c2] }];
    } else if (type === "operatePart") {
      range = [
        {
          row: [r1 + offset_r, range2.row[1] + offset_r],
          column: [c1 + offset_c, c2 + offset_c],
        },
      ];
    }
  } else if (
    r2 >= range2.row[0] &&
    r2 <= range2.row[1] &&
    c1 >= range2.column[0] &&
    c2 <= range2.column[1]
  ) {
    if (type === "allPart") {
      range = [
        { row: [r1, range2.row[0] - 1], column: [c1, c2] },
        {
          row: [range2.row[0] + offset_r, r2 + offset_r],
          column: [c1 + offset_c, c2 + offset_c],
        },
      ];
    } else if (type === "restPart") {
      range = [{ row: [r1, range2.row[0] - 1], column: [c1, c2] }];
    } else if (type === "operatePart") {
      range = [
        {
          row: [range2.row[0] + offset_r, r2 + offset_r],
          column: [c1 + offset_c, c2 + offset_c],
        },
      ];
    }
  } else if (
    r1 < range2.row[0] &&
    r2 > range2.row[1] &&
    c1 >= range2.column[0] &&
    c2 <= range2.column[1]
  ) {
    if (type === "allPart") {
      range = [
        { row: [r1, range2.row[0] - 1], column: [c1, c2] },
        { row: [range2.row[1] + 1, r2], column: [c1, c2] },
        {
          row: [range2.row[0] + offset_r, range2.row[1] + offset_r],
          column: [c1 + offset_c, c2 + offset_c],
        },
      ];
    } else if (type === "restPart") {
      range = [
        { row: [r1, range2.row[0] - 1], column: [c1, c2] },
        { row: [range2.row[1] + 1, r2], column: [c1, c2] },
      ];
    } else if (type === "operatePart") {
      range = [
        {
          row: [range2.row[0] + offset_r, range2.row[1] + offset_r],
          column: [c1 + offset_c, c2 + offset_c],
        },
      ];
    }
  } else if (
    c1 >= range2.column[0] &&
    c1 <= range2.column[1] &&
    r1 >= range2.row[0] &&
    r2 <= range2.row[1]
  ) {
    if (type === "allPart") {
      range = [
        { row: [r1, r2], column: [range2.column[1] + 1, c2] },
        {
          row: [r1 + offset_r, r2 + offset_r],
          column: [c1 + offset_c, range2.column[1] + offset_c],
        },
      ];
    } else if (type === "restPart") {
      range = [{ row: [r1, r2], column: [range2.column[1] + 1, c2] }];
    } else if (type === "operatePart") {
      range = [
        {
          row: [r1 + offset_r, r2 + offset_r],
          column: [c1 + offset_c, range2.column[1] + offset_c],
        },
      ];
    }
  } else if (
    c2 >= range2.column[0] &&
    c2 <= range2.column[1] &&
    r1 >= range2.row[0] &&
    r2 <= range2.row[1]
  ) {
    if (type === "allPart") {
      range = [
        { row: [r1, r2], column: [c1, range2.column[0] - 1] },
        {
          row: [r1 + offset_r, r2 + offset_r],
          column: [range2.column[0] + offset_c, c2 + offset_c],
        },
      ];
    } else if (type === "restPart") {
      range = [{ row: [r1, r2], column: [c1, range2.column[0] - 1] }];
    } else if (type === "operatePart") {
      range = [
        {
          row: [r1 + offset_r, r2 + offset_r],
          column: [range2.column[0] + offset_c, c2 + offset_c],
        },
      ];
    }
  } else if (
    c1 < range2.column[0] &&
    c2 > range2.column[1] &&
    r1 >= range2.row[0] &&
    r2 <= range2.row[1]
  ) {
    if (type === "allPart") {
      range = [
        { row: [r1, r2], column: [c1, range2.column[0] - 1] },
        { row: [r1, r2], column: [range2.column[1] + 1, c2] },
        {
          row: [r1 + offset_r, r2 + offset_r],
          column: [range2.column[0] + offset_c, range2.column[1] + offset_c],
        },
      ];
    } else if (type === "restPart") {
      range = [
        { row: [r1, r2], column: [c1, range2.column[0] - 1] },
        { row: [r1, r2], column: [range2.column[1] + 1, c2] },
      ];
    } else if (type === "operatePart") {
      range = [
        {
          row: [r1 + offset_r, r2 + offset_r],
          column: [range2.column[0] + offset_c, range2.column[1] + offset_c],
        },
      ];
    }
  } else if (
    r1 >= range2.row[0] &&
    r1 <= range2.row[1] &&
    c1 >= range2.column[0] &&
    c1 <= range2.column[1]
  ) {
    if (type === "allPart") {
      range = [
        { row: [r1, range2.row[1]], column: [range2.column[1] + 1, c2] },
        { row: [range2.row[1] + 1, r2], column: [c1, c2] },
        {
          row: [r1 + offset_r, range2.row[1] + offset_r],
          column: [c1 + offset_c, range2.column[1] + offset_c],
        },
      ];
    } else if (type === "restPart") {
      range = [
        { row: [r1, range2.row[1]], column: [range2.column[1] + 1, c2] },
        { row: [range2.row[1] + 1, r2], column: [c1, c2] },
      ];
    } else if (type === "operatePart") {
      range = [
        {
          row: [r1 + offset_r, range2.row[1] + offset_r],
          column: [c1 + offset_c, range2.column[1] + offset_c],
        },
      ];
    }
  } else if (
    r1 >= range2.row[0] &&
    r1 <= range2.row[1] &&
    c2 >= range2.column[0] &&
    c2 <= range2.column[1]
  ) {
    if (type === "allPart") {
      range = [
        { row: [r1, range2.row[1]], column: [c1, range2.column[0] - 1] },
        { row: [range2.row[1] + 1, r2], column: [c1, c2] },
        {
          row: [r1 + offset_r, range2.row[1] + offset_r],
          column: [range2.column[0] + offset_c, c2 + offset_c],
        },
      ];
    } else if (type === "restPart") {
      range = [
        { row: [r1, range2.row[1]], column: [c1, range2.column[0] - 1] },
        { row: [range2.row[1] + 1, r2], column: [c1, c2] },
      ];
    } else if (type === "operatePart") {
      range = [
        {
          row: [r1 + offset_r, range2.row[1] + offset_r],
          column: [range2.column[0] + offset_c, c2 + offset_c],
        },
      ];
    }
  } else if (
    r2 >= range2.row[0] &&
    r2 <= range2.row[1] &&
    c1 >= range2.column[0] &&
    c1 <= range2.column[1]
  ) {
    if (type === "allPart") {
      range = [
        { row: [r1, range2.row[0] - 1], column: [c1, c2] },
        { row: [range2.row[0], r2], column: [range2.column[1] + 1, c2] },
        {
          row: [range2.row[0] + offset_r, r2 + offset_r],
          column: [c1 + offset_c, range2.column[1] + offset_c],
        },
      ];
    } else if (type === "restPart") {
      range = [
        { row: [r1, range2.row[0] - 1], column: [c1, c2] },
        { row: [range2.row[0], r2], column: [range2.column[1] + 1, c2] },
      ];
    } else if (type === "operatePart") {
      range = [
        {
          row: [range2.row[0] + offset_r, r2 + offset_r],
          column: [c1 + offset_c, range2.column[1] + offset_c],
        },
      ];
    }
  } else if (
    r2 >= range2.row[0] &&
    r2 <= range2.row[1] &&
    c2 >= range2.column[0] &&
    c2 <= range2.column[1]
  ) {
    if (type === "allPart") {
      range = [
        { row: [r1, range2.row[0] - 1], column: [c1, c2] },
        { row: [range2.row[0], r2], column: [c1, range2.column[0] - 1] },
        {
          row: [range2.row[0] + offset_r, r2 + offset_r],
          column: [range2.column[0] + offset_c, c2 + offset_c],
        },
      ];
    } else if (type === "restPart") {
      range = [
        { row: [r1, range2.row[0] - 1], column: [c1, c2] },
        { row: [range2.row[0], r2], column: [c1, range2.column[0] - 1] },
      ];
    } else if (type === "operatePart") {
      range = [
        {
          row: [range2.row[0] + offset_r, r2 + offset_r],
          column: [range2.column[0] + offset_c, c2 + offset_c],
        },
      ];
    }
  } else if (
    r1 < range2.row[0] &&
    r2 > range2.row[1] &&
    c1 >= range2.column[0] &&
    c1 <= range2.column[1]
  ) {
    if (type === "allPart") {
      range = [
        { row: [r1, range2.row[0] - 1], column: [c1, c2] },
        {
          row: [range2.row[0], range2.row[1]],
          column: [range2.column[1] + 1, c2],
        },
        { row: [range2.row[1] + 1, r2], column: [c1, c2] },
        {
          row: [range2.row[0] + offset_r, range2.row[1] + offset_r],
          column: [c1 + offset_c, range2.column[1] + offset_c],
        },
      ];
    } else if (type === "restPart") {
      range = [
        { row: [r1, range2.row[0] - 1], column: [c1, c2] },
        {
          row: [range2.row[0], range2.row[1]],
          column: [range2.column[1] + 1, c2],
        },
        { row: [range2.row[1] + 1, r2], column: [c1, c2] },
      ];
    } else if (type === "operatePart") {
      range = [
        {
          row: [range2.row[0] + offset_r, range2.row[1] + offset_r],
          column: [c1 + offset_c, range2.column[1] + offset_c],
        },
      ];
    }
  } else if (
    r1 < range2.row[0] &&
    r2 > range2.row[1] &&
    c2 >= range2.column[0] &&
    c2 <= range2.column[1]
  ) {
    if (type === "allPart") {
      range = [
        { row: [r1, range2.row[0] - 1], column: [c1, c2] },
        {
          row: [range2.row[0], range2.row[1]],
          column: [c1, range2.column[0] - 1],
        },
        { row: [range2.row[1] + 1, r2], column: [c1, c2] },
        {
          row: [range2.row[0] + offset_r, range2.row[1] + offset_r],
          column: [range2.column[0] + offset_c, c2 + offset_c],
        },
      ];
    } else if (type === "restPart") {
      range = [
        { row: [r1, range2.row[0] - 1], column: [c1, c2] },
        {
          row: [range2.row[0], range2.row[1]],
          column: [c1, range2.column[0] - 1],
        },
        { row: [range2.row[1] + 1, r2], column: [c1, c2] },
      ];
    } else if (type === "operatePart") {
      range = [
        {
          row: [range2.row[0] + offset_r, range2.row[1] + offset_r],
          column: [range2.column[0] + offset_c, c2 + offset_c],
        },
      ];
    }
  } else if (
    c1 < range2.column[0] &&
    c2 > range2.column[1] &&
    r1 >= range2.row[0] &&
    r1 <= range2.row[1]
  ) {
    if (type === "allPart") {
      range = [
        { row: [r1, range2.row[1]], column: [c1, range2.column[0] - 1] },
        { row: [r1, range2.row[1]], column: [range2.column[1] + 1, c2] },
        { row: [range2.row[1] + 1, r2], column: [c1, c2] },
        {
          row: [r1 + offset_r, range2.row[1] + offset_r],
          column: [range2.column[0] + offset_c, range2.column[1] + offset_c],
        },
      ];
    } else if (type === "restPart") {
      range = [
        { row: [r1, range2.row[1]], column: [c1, range2.column[0] - 1] },
        { row: [r1, range2.row[1]], column: [range2.column[1] + 1, c2] },
        { row: [range2.row[1] + 1, r2], column: [c1, c2] },
      ];
    } else if (type === "operatePart") {
      range = [
        {
          row: [r1 + offset_r, range2.row[1] + offset_r],
          column: [range2.column[0] + offset_c, range2.column[1] + offset_c],
        },
      ];
    }
  } else if (
    c1 < range2.column[0] &&
    c2 > range2.column[1] &&
    r2 >= range2.row[0] &&
    r2 <= range2.row[1]
  ) {
    if (type === "allPart") {
      range = [
        { row: [r1, range2.row[0] - 1], column: [c1, c2] },
        { row: [range2.row[0], r2], column: [c1, range2.column[0] - 1] },
        { row: [range2.row[0], r2], column: [range2.column[1] + 1, c2] },
        {
          row: [range2.row[0] + offset_r, r2 + offset_r],
          column: [range2.column[0] + offset_c, range2.column[1] + offset_c],
        },
      ];
    } else if (type === "restPart") {
      range = [
        { row: [r1, range2.row[0] - 1], column: [c1, c2] },
        { row: [range2.row[0], r2], column: [c1, range2.column[0] - 1] },
        { row: [range2.row[0], r2], column: [range2.column[1] + 1, c2] },
      ];
    } else if (type === "operatePart") {
      range = [
        {
          row: [range2.row[0] + offset_r, r2 + offset_r],
          column: [range2.column[0] + offset_c, range2.column[1] + offset_c],
        },
      ];
    }
  } else if (
    r1 < range2.row[0] &&
    r2 > range2.row[1] &&
    c1 < range2.column[0] &&
    c2 > range2.column[1]
  ) {
    if (type === "allPart") {
      range = [
        { row: [r1, range2.row[0] - 1], column: [c1, c2] },
        {
          row: [range2.row[0], range2.row[1]],
          column: [c1, range2.column[0] - 1],
        },
        {
          row: [range2.row[0], range2.row[1]],
          column: [range2.column[1] + 1, c2],
        },
        { row: [range2.row[1] + 1, r2], column: [c1, c2] },
        {
          row: [range2.row[0] + offset_r, range2.row[1] + offset_r],
          column: [range2.column[0] + offset_c, range2.column[1] + offset_c],
        },
      ];
    } else if (type === "restPart") {
      range = [
        { row: [r1, range2.row[0] - 1], column: [c1, c2] },
        {
          row: [range2.row[0], range2.row[1]],
          column: [c1, range2.column[0] - 1],
        },
        {
          row: [range2.row[0], range2.row[1]],
          column: [range2.column[1] + 1, c2],
        },
        { row: [range2.row[1] + 1, r2], column: [c1, c2] },
      ];
    } else if (type === "operatePart") {
      range = [
        {
          row: [range2.row[0] + offset_r, range2.row[1] + offset_r],
          column: [range2.column[0] + offset_c, range2.column[1] + offset_c],
        },
      ];
    }
  } else {
    if (type === "allPart") {
      range = [{ row: [r1, r2], column: [c1, c2] }];
    } else if (type === "restPart") {
      range = [{ row: [r1, r2], column: [c1, c2] }];
    } else if (type === "operatePart") {
      range = [];
    }
  }

  return range;
}
