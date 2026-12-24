import _ from "lodash";
import {
  checkDeleteRowCol,
  checkPivotReports,
  checkProtection,
} from "./protection";
import { Context } from "../context";
import { Cell, CellMatrix, Sheet, SheetConfig } from "../types";
import { getSheetIndex } from "../utils";
import {
  adjustReferences,
  MAX_COLUMNS,
  MAX_ROWS,
  recalcAfterStructuralChange,
} from "./refAdjust";
import { checkDataTables } from "./dataTableMoves";
import { adjustFrozenForDelete, adjustFrozenForInsert } from "./freeze";
// eslint-disable-next-line import/no-cycle
import { onSpillStructureChange, spillAnchorsOf } from "./spill";
// names, tables, charts and notes follow structural changes through the
// reference adjusters registered by modelSync (run by adjustReferences)
import "./modelSync";
import { rowsHiddenByFilter, skippedRanges } from "./filteredRows";
import { formatsOf } from "./merge";
import { inheritedSize, insertionInherits } from "./sheetGeometry";
// eslint-disable-next-line import/no-cycle
import { borderTypesOfPart, syncLiveFilter } from "./moveCells";
import { filterOwnedRows } from "./tables";

type Axis = "row" | "column";
type AdvancedFilter = NonNullable<Sheet["advancedFilter"]>;

/** The borders new rows or columns at `at` take from the one before them. */
function inheritedBorders(
  borderInfo: any[] | undefined,
  axis: Axis,
  at: number,
  count: number
) {
  const out: any[] = [];
  const index = axis === "row" ? "row_index" : "col_index";
  borderInfo?.forEach((entry) => {
    if (entry.rangeType === "cell") {
      if (entry.value[index] !== at - 1) return;
      for (let i = at; i < at + count; i += 1) {
        out.push({ ...entry, value: { ...entry.value, [index]: i } });
      }
      return;
    }
    if (entry.rangeType !== "range" || entry.borderType === "border-none") {
      return;
    }
    // a range that goes on after them grows instead
    (entry.range ?? []).forEach((range: any) => {
      if (range[axis][1] !== at - 1) return;
      const whole = { row: range.row, column: range.column };
      const last = { ...whole, [axis]: [at - 1, at - 1] };
      borderTypesOfPart(entry.borderType, whole, last).forEach((borderType) =>
        out.push({
          rangeType: "range",
          borderType,
          color: entry.color,
          style: entry.style,
          range: _.times(count, (i) => ({
            ...whole,
            [axis]: [at + i, at + i],
          })),
        })
      );
    });
  });
  return out;
}

/** An in-place advanced filter after a structural change; none without list. */
function moveAdvancedFilter(
  file: Sheet,
  axis: Axis,
  move: (span: [number, number]) => [number, number] | null
) {
  const state = file.advancedFilter;
  if (!state) return;
  const span = move(state.list[axis]);
  if (!span) {
    delete file.advancedFilter;
    return;
  }
  const next: AdvancedFilter = {
    list: { ...state.list, [axis]: span },
    hidden: state.hidden,
  };
  if (axis === "row") {
    next.hidden = state.hidden.flatMap((r) => move([r, r])?.[0] ?? []);
  }
  file.advancedFilter = next;
}

/** The read-only cells of a sheet after a structural change. */
function moveReadOnlyCells(
  config: SheetConfig,
  axis: Axis,
  move: (span: [number, number]) => [number, number] | null
) {
  if (!config.cellReadOnly) return;
  const next: Record<string, number> = {};
  _.forEach(config.cellReadOnly, (value, key) => {
    const [r, c] = key.split("_").map(Number);
    const at = move(axis === "row" ? [r, r] : [c, c])?.[0];
    if (at == null) return;
    next[axis === "row" ? `${at}_${c}` : `${r}_${at}`] = value;
  });
  config.cellReadOnly = next;
}

/**
 * The rows of a span without those a filter hides, as whole spans: what Excel
 * deletes when rows of a filtered list are deleted.
 */
export function visibleRowSpans(
  ctx: Context,
  start: number,
  end: number,
  sheetId: string = ctx.currentSheetId
): [number, number][] {
  const hidden = rowsHiddenByFilter(ctx, sheetId);
  return skippedRanges(
    { row: [start, end], column: [0, 0] },
    (r) => !hidden(r)
  ).map(({ row }) => row);
}

const refreshLocalMergeData = (merge_new: Record<string, any>, file: Sheet) => {
  Object.entries(merge_new).forEach(([, v]) => {
    const { r, c, rs, cs } = v as {
      r: number;
      c: number;
      rs: number;
      cs: number;
    };

    for (let i = r; i < r + rs; i += 1) {
      for (let j = c; j < c + cs; j += 1) {
        if (file?.data?.[i]?.[j]) {
          file.data[i][j] = { ...file.data[i][j], mc: { r, c } };
        }
      }
    }

    if (file?.data?.[r]?.[c]) {
      file.data[r][c] = { ...file.data[r][c], mc: { r, c, rs, cs } };
    }
  });
};

/** A new cell between two others, with the formats of the first (Excel). */
function newCellBetween(
  before: Cell | null | undefined,
  after: Cell | null | undefined
): Cell | null {
  const formats = before ? formatsOf(before) : {};
  if (before?.sourceBorder) formats.sourceBorder = before.sourceBorder;
  // refreshLocalMergeData marks the cells of a merged area that exist
  const { mc } = after ?? {};
  const joins = mc && mc.r === before?.mc?.r && mc.c === before.mc.c;
  return joins || !_.isEmpty(formats) ? formats : null;
}

export function insertRowCol(
  ctx: Context,
  op: {
    type: "row" | "column";
    index: number;
    count: number;
    direction: "lefttop" | "rightbottom";
    id: string;
  },
  changeSelection: boolean = true,
  /** already done by another editor: what is allowed here does not matter */
  applied: boolean = false
) {
  let { count, id } = op;
  const { type, index, direction } = op;
  id = id || ctx.currentSheetId;

  const insertAction = type === "row" ? "insertRows" : "insertColumns";
  if (!applied && !checkProtection(ctx, insertAction, null, id)) return;
  const from = direction === "rightbottom" ? index + 1 : index;
  const following =
    type === "row"
      ? { row: [from, Infinity], column: [0, Infinity] }
      : { row: [0, Infinity], column: [from, Infinity] };
  if (
    !applied &&
    !checkPivotReports(ctx, [following], id, { sheetId: id, range: following })
  ) {
    return;
  }

  const curOrder = getSheetIndex(ctx, id);
  if (curOrder == null) return;

  const file = ctx.luckysheetfile[curOrder];
  if (!file) return;

  const d = file.data;
  if (!d) return;
  // spill anchors as they are before the change (see onSpillStructureChange)
  const spillAnchors = spillAnchorsOf(ctx, id);

  const cfg = file.config || {};

  if (changeSelection && !applied) {
    if (type === "row") {
      if (cfg.rowReadOnly?.[index]) {
        throw new Error("readOnly");
      }
    } else {
      if (cfg.colReadOnly?.[index]) {
        throw new Error("readOnly");
      }
    }
  }

  if (type === "row" && d.length + count > MAX_ROWS) {
    throw new Error("maxExceeded");
  }

  if (type === "column" && d[0] && d[0].length + count > MAX_COLUMNS) {
    throw new Error("maxExceeded");
  }

  count = Math.floor(count);

  // the first new row or column; it and the others take the formats of the
  // one before them (Excel), unless they only extend the sheet
  const first = direction === "lefttop" ? index : index + 1;
  const change = {
    type: "insert",
    sheetId: id,
    axis: type,
    index: first,
    count,
  } as const;
  if (!applied && !checkDataTables(ctx, change)) return;
  const insertion = { sheetId: id, axis: type, index: first };
  const inherits = insertionInherits(ctx, insertion);
  const newSize = inheritedSize(ctx, insertion);
  const newBorders = inherits
    ? inheritedBorders(cfg.borderInfo, type, first, count)
    : [];
  const grow = ([a, b]: [number, number]): [number, number] => [
    a >= first ? a + count : a,
    b >= first ? b + count : b,
  ];
  moveAdvancedFilter(file, type, grow);
  moveReadOnlyCells(cfg, type, grow);

  if (cfg.merge == null) {
    cfg.merge = {};
  }

  const merge_new: any = {};
  _.forEach(cfg.merge, (mc) => {
    const { r, c, rs, cs } = mc;

    if (type === "row") {
      if (index < r) {
        merge_new[`${r + count}_${c}`] = { r: r + count, c, rs, cs };
      } else if (index === r) {
        if (direction === "lefttop") {
          merge_new[`${r + count}_${c}`] = {
            r: r + count,
            c,
            rs,
            cs,
          };
        } else {
          // a row below a merge of one row is outside of it
          merge_new[`${r}_${c}`] = { r, c, rs: rs > 1 ? rs + count : rs, cs };
        }
      } else if (index < r + rs - 1) {
        merge_new[`${r}_${c}`] = { r, c, rs: rs + count, cs };
      } else if (index === r + rs - 1) {
        if (direction === "lefttop") {
          merge_new[`${r}_${c}`] = { r, c, rs: rs + count, cs };
        } else {
          merge_new[`${r}_${c}`] = { r, c, rs, cs };
        }
      } else {
        merge_new[`${r}_${c}`] = { r, c, rs, cs };
      }
    } else if (type === "column") {
      if (index < c) {
        merge_new[`${r}_${c + count}`] = {
          r,
          c: c + count,
          rs,
          cs,
        };
      } else if (index === c) {
        if (direction === "lefttop") {
          merge_new[`${r}_${c + count}`] = {
            r,
            c: c + count,
            rs,
            cs,
          };
        } else {
          merge_new[`${r}_${c}`] = { r, c, rs, cs: cs > 1 ? cs + count : cs };
        }
      } else if (index < c + cs - 1) {
        merge_new[`${r}_${c}`] = { r, c, rs, cs: cs + count };
      } else if (index === c + cs - 1) {
        if (direction === "lefttop") {
          merge_new[`${r}_${c}`] = { r, c, rs, cs: cs + count };
        } else {
          merge_new[`${r}_${c}`] = { r, c, rs, cs };
        }
      } else {
        merge_new[`${r}_${c}`] = { r, c, rs, cs };
      }
    }
  });
  cfg.merge = merge_new;

  // then move the calcChain entries of this sheet
  adjustReferences(ctx, change);
  const newCalcChain = [];
  const { calcChain } = file;
  if (calcChain != null) {
    for (let i = 0; i < calcChain.length; i += 1) {
      const calc: any = _.cloneDeep(calcChain[i]);
      const pos = type === "row" ? calc.r : calc.c;
      if (
        (direction === "lefttop" && pos >= index) ||
        (direction === "rightbottom" && pos > index)
      ) {
        if (type === "row") calc.r += count;
        else calc.c += count;
      }
      newCalcChain.push(calc);
    }
  }

  const { filter_select } = file;
  const { filter } = file;
  let newFilterObj: any = null;
  if (!_.isEmpty(filter_select) && filter_select != null) {
    newFilterObj = { filter_select: null, filter: null };

    let f_r1 = filter_select.row[0];
    let f_r2 = filter_select.row[1];
    let f_c1 = filter_select.column[0];
    let f_c2 = filter_select.column[1];

    if (type === "row") {
      if (f_r1 < index) {
        if (f_r2 === index && direction === "lefttop") {
          f_r2 += count;
        } else if (f_r2 > index) {
          f_r2 += count;
        }
      } else if (f_r1 === index) {
        if (direction === "lefttop") {
          f_r1 += count;
          f_r2 += count;
        } else if (direction === "rightbottom" && f_r2 > index) {
          f_r2 += count;
        }
      } else {
        f_r1 += count;
        f_r2 += count;
      }

      if (filter != null) {
        newFilterObj.filter = {};

        _.forEach(filter, (v, k) => {
          const f_rowhidden = filter[k].rowhidden;
          const f_rowhidden_new: any = {};
          _.forEach(f_rowhidden, (v1, nstr) => {
            const n = parseFloat(nstr);

            if (n < index) {
              f_rowhidden_new[n] = 0;
            } else if (n === index) {
              if (direction === "lefttop") {
                f_rowhidden_new[n + count] = 0;
              } else if (direction === "rightbottom") {
                f_rowhidden_new[n] = 0;
              }
            } else {
              f_rowhidden_new[n + count] = 0;
            }
          });
          newFilterObj.filter[k] = _.cloneDeep(filter[k]);
          newFilterObj.filter[k].rowhidden = f_rowhidden_new;
          newFilterObj.filter[k].str = f_r1;
          newFilterObj.filter[k].edr = f_r2;
        });
      }
    } else if (type === "column") {
      if (f_c1 < index) {
        if (f_c2 === index && direction === "lefttop") {
          f_c2 += count;
        } else if (f_c2 > index) {
          f_c2 += count;
        }
      } else if (f_c1 === index) {
        if (direction === "lefttop") {
          f_c1 += count;
          f_c2 += count;
        } else if (direction === "rightbottom" && f_c2 > index) {
          f_c2 += count;
        }
      } else {
        f_c1 += count;
        f_c2 += count;
      }

      if (filter != null) {
        newFilterObj.filter = {};

        _.forEach(filter, (v, k) => {
          let f_cindex = filter[k].cindex;

          if (f_cindex === index && direction === "lefttop") {
            f_cindex += count;
          } else if (f_cindex > index) {
            f_cindex += count;
          }

          newFilterObj.filter[f_cindex - f_c1] = _.cloneDeep(filter[k]);
          newFilterObj.filter[f_cindex - f_c1].cindex = f_cindex;
          newFilterObj.filter[f_cindex - f_c1].stc = f_c1;
          newFilterObj.filter[f_cindex - f_c1].edc = f_c2;
        });
      }
    }

    newFilterObj.filter_select = { row: [f_r1, f_r2], column: [f_c1, f_c2] };
  }

  // rows hidden by the filter are in cfg.rowhidden, which is shifted below
  // (adding their new positions here would shift them twice)

  const CFarr = file.luckysheet_conditionformat_save;
  const newCFarr = [];
  if (CFarr != null && CFarr.length > 0) {
    for (let i = 0; i < CFarr.length; i += 1) {
      const cf_range = CFarr[i].cellrange;
      const cf_new_range = [];

      for (let j = 0; j < cf_range.length; j += 1) {
        let CFr1 = cf_range[j].row[0];
        let CFr2 = cf_range[j].row[1];
        let CFc1 = cf_range[j].column[0];
        let CFc2 = cf_range[j].column[1];

        if (type === "row") {
          if (CFr1 < index) {
            if (CFr2 === index && direction === "lefttop") {
              CFr2 += count;
            } else if (CFr2 > index) {
              CFr2 += count;
            }
          } else if (CFr1 === index) {
            if (direction === "lefttop") {
              CFr1 += count;
              CFr2 += count;
            } else if (direction === "rightbottom" && CFr2 > index) {
              CFr2 += count;
            }
          } else {
            CFr1 += count;
            CFr2 += count;
          }
        } else if (type === "column") {
          if (CFc1 < index) {
            if (CFc2 === index && direction === "lefttop") {
              CFc2 += count;
            } else if (CFc2 > index) {
              CFc2 += count;
            }
          } else if (CFc1 === index) {
            if (direction === "lefttop") {
              CFc1 += count;
              CFc2 += count;
            } else if (direction === "rightbottom" && CFc2 > index) {
              CFc2 += count;
            }
          } else {
            CFc1 += count;
            CFc2 += count;
          }
        }

        cf_new_range.push({ row: [CFr1, CFr2], column: [CFc1, CFc2] });
      }

      const cf = _.clone(CFarr[i]);
      cf.cellrange = cf_new_range;

      newCFarr.push(cf);
    }
  }

  const AFarr = file.luckysheet_alternateformat_save;
  const newAFarr = [];
  if (AFarr != null && AFarr.length > 0) {
    for (let i = 0; i < AFarr.length; i += 1) {
      let AFr1 = AFarr[i].cellrange.row[0];
      let AFr2 = AFarr[i].cellrange.row[1];
      let AFc1 = AFarr[i].cellrange.column[0];
      let AFc2 = AFarr[i].cellrange.column[1];

      const af = _.clone(AFarr[i]);

      if (type === "row") {
        if (AFr1 < index) {
          if (AFr2 === index && direction === "lefttop") {
            AFr2 += count;
          } else if (AFr2 > index) {
            AFr2 += count;
          }
        } else if (AFr1 === index) {
          if (direction === "lefttop") {
            AFr1 += count;
            AFr2 += count;
          } else if (direction === "rightbottom" && AFr2 > index) {
            AFr2 += count;
          }
        } else {
          AFr1 += count;
          AFr2 += count;
        }
      } else if (type === "column") {
        if (AFc1 < index) {
          if (AFc2 === index && direction === "lefttop") {
            AFc2 += count;
          } else if (AFc2 > index) {
            AFc2 += count;
          }
        } else if (AFc1 === index) {
          if (direction === "lefttop") {
            AFc1 += count;
            AFc2 += count;
          } else if (direction === "rightbottom" && AFc2 > index) {
            AFc2 += count;
          }
        } else {
          AFc1 += count;
          AFc2 += count;
        }
      }

      af.cellrange = { row: [AFr1, AFr2], column: [AFc1, AFc2] };

      newAFarr.push(af);
    }
  }

  // frozen panes stay on the same rows/columns
  adjustFrozenForInsert(
    file,
    type,
    direction === "lefttop" ? index : index + 1,
    count
  );

  // new cells take the validation of the ones before them, like the formats
  const { dataVerification } = file;
  const newDataVerification: any = {};
  _.forEach(dataVerification, (item, key) => {
    const [r, c] = key.split("_").map(Number);
    const pos = type === "row" ? r : c;
    const at = (i: number) => (type === "row" ? `${i}_${c}` : `${r}_${i}`);
    newDataVerification[at(pos >= first ? pos + count : pos)] = item;
    if (!inherits || pos !== first - 1) return;
    for (let i = 0; i < count; i += 1) {
      newDataVerification[at(first + i)] = _.omit(item, "checked");
    }
  });

  const { hyperlink } = file;
  const newHyperlink: any = {};
  if (hyperlink != null) {
    _.forEach(hyperlink, (v, key) => {
      const r = Number(key.split("_")[0]);
      const c = Number(key.split("_")[1]);
      const item = hyperlink[key];

      if (type === "row") {
        if (index < r) {
          newHyperlink[`${r + count}_${c}`] = item;
        } else if (index === r) {
          if (direction === "lefttop") {
            newHyperlink[`${r + count}_${c}`] = item;
          } else {
            newHyperlink[`${r}_${c}`] = item;
          }
        } else {
          newHyperlink[`${r}_${c}`] = item;
        }
      } else if (type === "column") {
        if (index < c) {
          newHyperlink[`${r}_${c + count}`] = item;
        } else if (index === c) {
          if (direction === "lefttop") {
            newHyperlink[`${r}_${c + count}`] = item;
          } else {
            newHyperlink[`${r}_${c}`] = item;
          }
        } else {
          newHyperlink[`${r}_${c}`] = item;
        }
      }
    });
  }

  // oxlint-disable-next-line no-unused-vars -- legacy, kept for the commented-out rc payload
  let type1;
  if (type === "row") {
    type1 = "r";

    if (cfg.rowlen != null) {
      const rowlen_new: any = {};

      _.forEach(cfg.rowlen, (v, rstr) => {
        const r = parseFloat(rstr);

        if (r < index) {
          rowlen_new[r] = cfg.rowlen![r];
        } else if (r === index) {
          if (direction === "lefttop") {
            rowlen_new[r + count] = cfg.rowlen![r];
          } else if (direction === "rightbottom") {
            rowlen_new[r] = cfg.rowlen![r];
          }
        } else {
          rowlen_new[r + count] = cfg.rowlen![r];
        }
      });

      cfg.rowlen = rowlen_new;
    }

    if (cfg.rowReadOnly != null) {
      const rowReadOnly_new: Record<number, number> = {};

      _.forEach(cfg.rowReadOnly, (v, rstr) => {
        const r = parseFloat(rstr);
        const moves = direction === "lefttop" ? r >= index : r > index;
        rowReadOnly_new[moves ? r + count : r] = v;
      });

      cfg.rowReadOnly = rowReadOnly_new;
    }

    if (cfg.customHeight != null) {
      const customHeight_new: any = {};

      _.forEach(cfg.customHeight, (v, rstr) => {
        const r = parseFloat(rstr);

        if (r < index) {
          customHeight_new[r] = cfg.customHeight![r];
        } else if (r === index) {
          if (direction === "lefttop") {
            customHeight_new[r + count] = cfg.customHeight![r];
          } else if (direction === "rightbottom") {
            customHeight_new[r] = cfg.customHeight![r];
          }
        } else {
          customHeight_new[r + count] = cfg.customHeight![r];
        }
      });

      cfg.customHeight = customHeight_new;
    }

    if (cfg.rowhidden != null) {
      const rowhidden_new: any = {};

      _.forEach(cfg.rowhidden, (v, rstr) => {
        const r = parseFloat(rstr);

        if (r < index) {
          rowhidden_new[r] = cfg.rowhidden![r];
        } else if (r === index) {
          if (direction === "lefttop") {
            rowhidden_new[r + count] = cfg.rowhidden![r];
          } else if (direction === "rightbottom") {
            rowhidden_new[r] = cfg.rowhidden![r];
          }
        } else {
          rowhidden_new[r + count] = cfg.rowhidden![r];
        }
      });

      cfg.rowhidden = rowhidden_new;
    }

    const row = _.times(d[0].length, (c) =>
      inherits ? newCellBetween(d[first - 1][c], d[first][c]) : null
    );
    if (cfg.borderInfo && cfg.borderInfo.length > 0) {
      const borderInfo = [];

      for (let i = 0; i < cfg.borderInfo.length; i += 1) {
        const { rangeType } = cfg.borderInfo[i];

        if (rangeType === "range") {
          const borderRange = cfg.borderInfo[i].range;

          const emptyRange = [];

          for (let j = 0; j < borderRange.length; j += 1) {
            let bd_r1 = borderRange[j].row[0];
            let bd_r2 = borderRange[j].row[1];

            if (direction === "lefttop") {
              if (index <= bd_r1) {
                bd_r1 += count;
                bd_r2 += count;
              } else if (index <= bd_r2) {
                bd_r2 += count;
              }
            } else {
              if (index < bd_r1) {
                bd_r1 += count;
                bd_r2 += count;
              } else if (index < bd_r2) {
                bd_r2 += count;
              }
            }

            if (bd_r2 >= bd_r1) {
              emptyRange.push({
                row: [bd_r1, bd_r2],
                column: borderRange[j].column,
              });
            }
          }

          if (emptyRange.length > 0) {
            const bd_obj = {
              rangeType: "range",
              borderType: cfg.borderInfo[i].borderType,
              style: cfg.borderInfo[i].style,
              color: cfg.borderInfo[i].color,
              range: emptyRange,
            };

            borderInfo.push(bd_obj);
          }
        } else if (rangeType === "cell") {
          let { row_index } = cfg.borderInfo[i].value;

          if (direction === "lefttop") {
            if (index <= row_index) {
              row_index += count;
            }
          } else {
            if (index < row_index) {
              row_index += count;
            }
          }

          cfg.borderInfo[i].value.row_index = row_index;
          borderInfo.push(cfg.borderInfo[i]);
        }
      }

      cfg.borderInfo = borderInfo;
    }

    const newRows: CellMatrix = _.times(count, () => _.cloneDeep(row));

    d.splice(direction === "lefttop" ? index : index + 1, 0, ...newRows);
  } else {
    // eslint-disable-next-line @typescript-eslint/no-unused-vars
    type1 = "c";

    if (cfg.columnlen != null) {
      const columnlen_new: any = {};

      _.forEach(cfg.columnlen, (v, cstr) => {
        const c = parseFloat(cstr);

        if (c < index) {
          columnlen_new[c] = cfg.columnlen![c];
        } else if (c === index) {
          if (direction === "lefttop") {
            columnlen_new[c + count] = cfg.columnlen![c];
          } else if (direction === "rightbottom") {
            columnlen_new[c] = cfg.columnlen![c];
          }
        } else {
          columnlen_new[c + count] = cfg.columnlen![c];
        }
      });

      cfg.columnlen = columnlen_new;
    }

    if (cfg.colReadOnly != null) {
      const colReadOnly_new: Record<number, number> = {};

      _.forEach(cfg.colReadOnly, (v, cstr) => {
        const c = parseFloat(cstr);
        const moves = direction === "lefttop" ? c >= index : c > index;
        colReadOnly_new[moves ? c + count : c] = v;
      });

      cfg.colReadOnly = colReadOnly_new;
    }

    if (cfg.customWidth != null) {
      const customWidth_new: any = {};

      _.forEach(cfg.customWidth, (v, cstr) => {
        const c = parseFloat(cstr);

        if (c < index) {
          customWidth_new[c] = cfg.customWidth![c];
        } else if (c === index) {
          if (direction === "lefttop") {
            customWidth_new[c + count] = cfg.customWidth![c];
          } else if (direction === "rightbottom") {
            customWidth_new[c] = cfg.customWidth![c];
          }
        } else {
          customWidth_new[c + count] = cfg.customWidth![c];
        }
      });

      cfg.customWidth = customWidth_new;
    }

    if (cfg.colhidden != null) {
      const colhidden_new: any = {};

      _.forEach(cfg.colhidden, (v, cstr) => {
        const c = parseFloat(cstr);

        if (c < index) {
          colhidden_new[c] = cfg.colhidden![c];
        } else if (c === index) {
          if (direction === "lefttop") {
            colhidden_new[c + count] = cfg.colhidden![c];
          } else if (direction === "rightbottom") {
            colhidden_new[c] = cfg.colhidden![c];
          }
        } else {
          colhidden_new[c + count] = cfg.colhidden![c];
        }
      });

      cfg.colhidden = colhidden_new;
    }

    const col = d.map((cells) =>
      inherits ? newCellBetween(cells[first - 1], cells[first]) : null
    );
    if (cfg.borderInfo && cfg.borderInfo.length > 0) {
      const borderInfo = [];

      for (let i = 0; i < cfg.borderInfo.length; i += 1) {
        const { rangeType } = cfg.borderInfo[i];

        if (rangeType === "range") {
          const borderRange = cfg.borderInfo[i].range;

          const emptyRange = [];

          for (let j = 0; j < borderRange.length; j += 1) {
            let bd_c1 = borderRange[j].column[0];
            let bd_c2 = borderRange[j].column[1];

            if (direction === "lefttop") {
              if (index <= bd_c1) {
                bd_c1 += count;
                bd_c2 += count;
              } else if (index <= bd_c2) {
                bd_c2 += count;
              }
            } else {
              if (index < bd_c1) {
                bd_c1 += count;
                bd_c2 += count;
              } else if (index < bd_c2) {
                bd_c2 += count;
              }
            }

            if (bd_c2 >= bd_c1) {
              emptyRange.push({
                row: borderRange[j].row,
                column: [bd_c1, bd_c2],
              });
            }
          }

          if (emptyRange.length > 0) {
            const bd_obj = {
              rangeType: "range",
              borderType: cfg.borderInfo[i].borderType,
              style: cfg.borderInfo[i].style,
              color: cfg.borderInfo[i].color,
              range: emptyRange,
            };

            borderInfo.push(bd_obj);
          }
        } else if (rangeType === "cell") {
          let { col_index } = cfg.borderInfo[i].value;

          if (direction === "lefttop") {
            if (index <= col_index) {
              col_index += count;
            }
          } else {
            if (index < col_index) {
              col_index += count;
            }
          }

          cfg.borderInfo[i].value.col_index = col_index;
          borderInfo.push(cfg.borderInfo[i]);
        }
      }

      cfg.borderInfo = borderInfo;
    }

    for (let r = 0; r < d.length; r += 1) {
      const row = d[r];

      const cells = _.times(count, () => _.cloneDeep(col[r]));
      row.splice(direction === "lefttop" ? index : index + 1, 0, ...cells);
    }
  }

  if (newSize != null) {
    const lines = _.range(first, first + count);
    const [sizes, custom] =
      type === "row"
        ? (["rowlen", "customHeight"] as const)
        : (["columnlen", "customWidth"] as const);
    const byHand = cfg[custom]?.[first - 1];
    cfg[sizes] = {
      ...cfg[sizes],
      ..._.fromPairs(lines.map((i) => [i, newSize])),
    };
    if (byHand) {
      cfg[custom] = {
        ...cfg[custom],
        ..._.fromPairs(lines.map((i) => [i, byHand])),
      };
    }
  }
  if (newBorders.length > 0) {
    cfg.borderInfo = [...(cfg.borderInfo ?? []), ...newBorders];
  }

  file.data = d;
  file.config = cfg;
  file.calcChain = newCalcChain;
  if (newFilterObj != null) {
    file.filter = newFilterObj.filter;
    file.filter_select = newFilterObj.filter_select;
    syncLiveFilter(ctx, file);
  }
  file.luckysheet_conditionformat_save = newCFarr;
  file.luckysheet_alternateformat_save = newAFarr;
  file.dataVerification = newDataVerification;
  file.hyperlink = newHyperlink;
  if (file.id === ctx.currentSheetId) {
    ctx.config = cfg;
    // jfrefreshgrid_adRC(
    //   d,
    //   cfg,
    //   "addRC",
    //   {
    //     index,
    //     len: value,
    //     direction,
    //     rc: type1,
    //     restore: false,
    //   },
    //   newCalcChain,
    //   newFilterObj,
    //   newCFarr,
    //   newAFarr,
    //   newFreezen,
    //   newDataVerification,
    //   newHyperlink
    // );
  }

  let range = null;
  if (type === "row") {
    if (direction === "lefttop") {
      range = [
        { row: [index, index + count - 1], column: [0, d[0].length - 1] },
      ];
    } else {
      range = [
        { row: [index + 1, index + count], column: [0, d[0].length - 1] },
      ];
    }
    file.row = file.data.length;
  } else {
    if (direction === "lefttop") {
      range = [{ row: [0, d.length - 1], column: [index, index + count - 1] }];
    } else {
      range = [{ row: [0, d.length - 1], column: [index + 1, index + count] }];
    }
    file.column = file.data[0]?.length;
  }

  if (changeSelection) {
    file.luckysheet_select_save = range;
    if (file.id === ctx.currentSheetId) {
      ctx.luckysheet_select_save = range;
      // selectHightlightShow();
    }
  }

  refreshLocalMergeData(merge_new, file);
  recalcAfterStructuralChange(ctx);
  onSpillStructureChange(
    ctx,
    id,
    {
      type,
      insert: true,
      index: direction === "rightbottom" ? index + 1 : index,
      count,
    },
    spillAnchors
  );

  // if (type === "row") {
  //   const scrollLeft = $("#luckysheet-cell-main").scrollLeft();
  //   const scrollTop = $("#luckysheet-cell-main").scrollTop();
  //   const winH = $("#luckysheet-cell-main").height();
  //   const winW = $("#luckysheet-cell-main").width();

  //   const row = ctx.visibledatarow[range[0].row[1]];
  //   const row_pre =
  //     range[0].row[0] - 1 === -1 ? 0 : ctx.visibledatarow[range[0].row[0] - 1];

  //   if (row - scrollTop - winH + 20 > 0) {
  //     $("#luckysheet-scrollbar-y").scrollTop(row - winH + 20);
  //   } else if (row_pre - scrollTop - 20 < 0) {
  //     $("#luckysheet-scrollbar-y").scrollTop(row_pre - 20);
  //   }

  //   if (value > 30) {
  //     $("#luckysheet-row-count-show").hide();
  //   }
  // }
}

/** Whether rows or columns are read-only or hold read-only cells. */
function holdsReadOnly(
  cfg: SheetConfig,
  axis: Axis,
  start: number,
  end: number
) {
  const inside = (value: unknown, i: number) =>
    !!value && i >= start && i <= end;
  const lines = axis === "row" ? cfg.rowReadOnly : cfg.colReadOnly;
  return (
    _.some(lines, (value, i) => inside(value, Number(i))) ||
    _.some(cfg.cellReadOnly, (value, key) =>
      inside(value, Number(key.split("_")[axis === "row" ? 0 : 1]))
    )
  );
}

/**
 * The spans to delete one by one when the user deletes entire rows or
 * columns, from the end: rows a filter hides stay (Excel).
 */
export function spansToDelete(
  ctx: Context,
  type: "row" | "column",
  spans: number[][],
  sheetId: string = ctx.currentSheetId
): [number, number][] {
  return spans
    .flatMap(([start, end]): [number, number][] =>
      type === "row"
        ? visibleRowSpans(ctx, start, end, sheetId)
        : [[start, end]]
    )
    .sort((a, b) => b[0] - a[0]);
}

/**
 * Whether all these rows or columns can be deleted, so that a refused span
 * leaves the others as well. Tells about protection; throws Error("readOnly")
 * as deleteRowCol does.
 */
export function canDeleteSpans(
  ctx: Context,
  type: "row" | "column",
  spans: [number, number][],
  sheetId: string = ctx.currentSheetId
) {
  const index = getSheetIndex(ctx, sheetId);
  if (index == null) return false;
  const cfg = ctx.luckysheetfile[index].config ?? {};
  if (spans.some(([a, b]) => holdsReadOnly(cfg, type, a, b))) {
    throw new Error("readOnly");
  }
  return spans.every(
    ([start, end]) =>
      checkDeleteRowCol(ctx, type, start, end, sheetId) &&
      checkDataTables(ctx, { type: "delete", sheetId, axis: type, start, end })
  );
}

/**
 * Whether rows or columns can be inserted at all these spans, so that a
 * refused one leaves the others as well. Tells about protection; throws
 * Error("readOnly") or Error("maxExceeded") as insertRowCol does.
 */
export function canInsertSpans(
  ctx: Context,
  type: "row" | "column",
  spans: [number, number][],
  sheetId: string = ctx.currentSheetId
) {
  const index = getSheetIndex(ctx, sheetId);
  const file = index == null ? null : ctx.luckysheetfile[index];
  const data = file?.data;
  if (!data) return false;
  const lines =
    type === "row" ? file.config?.rowReadOnly : file.config?.colReadOnly;
  if (spans.some(([start]) => lines?.[start])) throw new Error("readOnly");
  const size = type === "row" ? data.length : (data[0]?.length ?? 0);
  if (
    size + _.sumBy(spans, ([start, end]) => end - start + 1) >
    (type === "row" ? MAX_ROWS : MAX_COLUMNS)
  ) {
    throw new Error("maxExceeded");
  }
  const action = type === "row" ? "insertRows" : "insertColumns";
  if (!checkProtection(ctx, action, null, sheetId)) return false;
  return spans.every(([start, end]) => {
    const following =
      type === "row"
        ? { row: [start, Infinity], column: [0, Infinity] }
        : { row: [0, Infinity], column: [start, Infinity] };
    return (
      checkPivotReports(ctx, [following], sheetId, {
        sheetId,
        range: following,
      }) &&
      checkDataTables(ctx, {
        type: "insert",
        sheetId,
        axis: type,
        index: start,
        count: end - start + 1,
      })
    );
  });
}

export function deleteRowCol(
  ctx: Context,
  op: {
    type: "row" | "column";
    start: number;
    end: number;
    id?: string;
  },
  /** already done by another editor: what is allowed here does not matter */
  applied: boolean = false
) {
  const { type } = op;
  let { start, end, id } = op;
  id = id || ctx.currentSheetId;

  if (!applied && !checkDeleteRowCol(ctx, type, start, end, id)) return;

  const curOrder = getSheetIndex(ctx, id);
  if (curOrder == null) return;

  const file = ctx.luckysheetfile[curOrder];
  if (!file) return;
  const cfg = file.config || {};
  if (!applied && holdsReadOnly(cfg, type, start, end)) {
    throw new Error("readOnly");
  }

  const d = file.data;
  if (!d) return;
  // spill anchors as they are before the change (see onSpillStructureChange)
  const spillAnchors = spillAnchorsOf(ctx, id);

  if (start < 0) {
    start = 0;
  }

  if (end < 0) {
    end = 0;
  }

  if (type === "row") {
    if (start > d.length - 1) {
      start = d.length - 1;
    }

    if (end > d.length - 1) {
      end = d.length - 1;
    }
  } else {
    if (start > d[0].length - 1) {
      start = d[0].length - 1;
    }

    if (end > d[0].length - 1) {
      end = d[0].length - 1;
    }
  }

  if (start > end) {
    return;
  }
  const change = {
    type: "delete",
    sheetId: id,
    axis: type,
    start,
    end,
  } as const;
  if (!applied && !checkDataTables(ctx, change)) return;

  const slen = end - start + 1;

  if (cfg.merge == null) {
    cfg.merge = {};
  }

  const merge_new: any = {};
  _.forEach(cfg.merge, (mc) => {
    const { r } = mc;
    const { c } = mc;
    const { rs } = mc;
    const { cs } = mc;

    if (type === "row") {
      if (r < start) {
        if (r + rs - 1 < start) {
          merge_new[`${r}_${c}`] = { r, c, rs, cs };
        } else if (r + rs - 1 >= start && r + rs - 1 < end) {
          merge_new[`${r}_${c}`] = { r, c, rs: start - r, cs };
        } else if (r + rs - 1 >= end) {
          merge_new[`${r}_${c}`] = { r, c, rs: rs - slen, cs };
        }
      } else if (r >= start && r <= end) {
        if (r + rs - 1 > end) {
          merge_new[`${start}_${c}`] = {
            r: start,
            c,
            rs: r + rs - 1 - end,
            cs,
          };
        }
      } else if (r > end) {
        merge_new[`${r - slen}_${c}`] = { r: r - slen, c, rs, cs };
      }
    } else if (type === "column") {
      if (c < start) {
        if (c + cs - 1 < start) {
          merge_new[`${r}_${c}`] = { r, c, rs, cs };
        } else if (c + cs - 1 >= start && c + cs - 1 < end) {
          merge_new[`${r}_${c}`] = { r, c, rs, cs: start - c };
        } else if (c + cs - 1 >= end) {
          merge_new[`${r}_${c}`] = { r, c, rs, cs: cs - slen };
        }
      } else if (c >= start && c <= end) {
        if (c + cs - 1 > end) {
          merge_new[`${r}_${start}`] = {
            r,
            c: start,
            rs,
            cs: c + cs - 1 - end,
          };
        }
      } else if (c > end) {
        merge_new[`${r}_${c - slen}`] = { r, c: c - slen, rs, cs };
      }
    }
  });
  // one remaining cell is no merge
  const unmerged = _.filter(merge_new, (mc) => mc.rs === 1 && mc.cs === 1);
  unmerged.forEach((mc) => delete merge_new[`${mc.r}_${mc.c}`]);
  cfg.merge = merge_new;

  // where a span goes; null when all of it is deleted
  const shrink = ([a, b]: [number, number]): [number, number] | null => {
    if (a >= start && b <= end) return null;
    const next = (i: number, inside: number) => {
      if (i < start) return i;
      return i > end ? i - slen : inside;
    };
    return [next(a, start), next(b, start - 1)];
  };
  const filterRows = Object.keys(filterOwnedRows(file)).map(Number);
  const released = [
    ...filterRows,
    ...(file.advancedFilter?.hidden ?? []),
  ].flatMap((r) => (type === "row" ? (shrink([r, r])?.[0] ?? []) : r));
  moveAdvancedFilter(file, type, shrink);
  moveReadOnlyCells(cfg, type, shrink);

  // ranges shrink, references to deleted cells become #REF!), then drop or
  // move the calcChain entries of this sheet
  adjustReferences(ctx, change);
  const newCalcChain = [];
  const { calcChain } = file;
  if (calcChain != null) {
    for (let i = 0; i < calcChain.length; i += 1) {
      const calc: any = _.cloneDeep(calcChain[i]);
      const pos = type === "row" ? calc.r : calc.c;
      if (pos < start || pos > end) {
        if (pos > end) {
          if (type === "row") calc.r -= slen;
          else calc.c -= slen;
        }
        newCalcChain.push(calc);
      }
    }
  }

  const { filter_select } = file;
  const { filter } = file;
  let newFilterObj: any = null;
  if (!_.isEmpty(filter_select) && filter_select != null) {
    newFilterObj = { filter_select: null, filter: null };

    let f_r1 = filter_select.row[0];
    let f_r2 = filter_select.row[1];
    let f_c1 = filter_select.column[0];
    let f_c2 = filter_select.column[1];

    if (type === "row") {
      if (f_r1 > end) {
        f_r1 -= slen;
        f_r2 -= slen;

        newFilterObj.filter_select = {
          row: [f_r1, f_r2],
          column: [f_c1, f_c2],
        };
      } else if (f_r1 < start) {
        if (f_r2 < start) {
        } else if (f_r2 <= end) {
          f_r2 = start - 1;
        } else {
          f_r2 -= slen;
        }

        newFilterObj.filter_select = {
          row: [f_r1, f_r2],
          column: [f_c1, f_c2],
        };
      }

      if (newFilterObj.filter_select != null && filter != null) {
        _.forEach(filter, (v, k) => {
          const f_rowhidden = filter[k].rowhidden;
          const f_rowhidden_new: any = {};
          _.forEach(f_rowhidden, (v1, nstr) => {
            const n = parseFloat(nstr);

            if (n < start) {
              f_rowhidden_new[n] = 0;
            } else if (n > end) {
              f_rowhidden_new[n - slen] = 0;
            }
          });

          newFilterObj.filter ??= {};
          newFilterObj.filter[k] = _.cloneDeep(filter[k]);
          newFilterObj.filter[k].rowhidden = f_rowhidden_new;
          newFilterObj.filter[k].str = f_r1;
          newFilterObj.filter[k].edr = f_r2;
        });
      }
    } else if (type === "column") {
      if (f_c1 > end) {
        f_c1 -= slen;
        f_c2 -= slen;

        newFilterObj.filter_select = {
          row: [f_r1, f_r2],
          column: [f_c1, f_c2],
        };
      } else if (f_c1 < start) {
        if (f_c2 < start) {
        } else if (f_c2 <= end) {
          f_c2 = start - 1;
        } else {
          f_c2 -= slen;
        }

        newFilterObj.filter_select = {
          row: [f_r1, f_r2],
          column: [f_c1, f_c2],
        };
      } else {
        if (f_c2 > end) {
          f_c1 = start;
          f_c2 -= slen;

          newFilterObj.filter_select = {
            row: [f_r1, f_r2],
            column: [f_c1, f_c2],
          };
        }
      }

      if (newFilterObj.filter_select != null && filter != null) {
        _.forEach(filter, (v, k) => {
          let f_cindex = filter[k].cindex;

          if (f_cindex < start) {
            if (newFilterObj.filter == null) {
              newFilterObj.filter = {};
            }

            newFilterObj.filter[f_cindex - f_c1] = _.cloneDeep(filter[k]);
            newFilterObj.filter[f_cindex - f_c1].edc = f_c2;
          } else if (f_cindex > end) {
            f_cindex -= slen;

            if (newFilterObj.filter == null) {
              newFilterObj.filter = {};
            }

            newFilterObj.filter[f_cindex - f_c1] = _.cloneDeep(filter[k]);
            newFilterObj.filter[f_cindex - f_c1].cindex = f_cindex;
            newFilterObj.filter[f_cindex - f_c1].stc = f_c1;
            newFilterObj.filter[f_cindex - f_c1].edc = f_c2;
          }
        });
      }
    }
  }

  // rows hidden by the filter are in cfg.rowhidden, which is shifted below
  // (adding their new positions here would shift them twice)

  const CFarr = file.luckysheet_conditionformat_save;
  const newCFarr = [];
  if (CFarr != null && CFarr.length > 0) {
    for (let i = 0; i < CFarr.length; i += 1) {
      const cf_range = CFarr[i].cellrange;
      const cf_new_range = [];

      for (let j = 0; j < cf_range.length; j += 1) {
        let CFr1 = cf_range[j].row[0];
        let CFr2 = cf_range[j].row[1];
        let CFc1 = cf_range[j].column[0];
        let CFc2 = cf_range[j].column[1];

        if (type === "row") {
          if (!(CFr1 >= start && CFr2 <= end)) {
            if (CFr1 > end) {
              CFr1 -= slen;
              CFr2 -= slen;
            } else if (CFr1 < start) {
              if (CFr2 < start) {
              } else if (CFr2 <= end) {
                CFr2 = start - 1;
              } else {
                CFr2 -= slen;
              }
            } else {
              if (CFr2 > end) {
                CFr1 = start;
                CFr2 -= slen;
              }
            }

            cf_new_range.push({ row: [CFr1, CFr2], column: [CFc1, CFc2] });
          }
        } else if (type === "column") {
          if (!(CFc1 >= start && CFc2 <= end)) {
            if (CFc1 > end) {
              CFc1 -= slen;
              CFc2 -= slen;
            } else if (CFc1 < start) {
              if (CFc2 < start) {
              } else if (CFc2 <= end) {
                CFc2 = start - 1;
              } else {
                CFc2 -= slen;
              }
            } else {
              if (CFc2 > end) {
                CFc1 = start;
                CFc2 -= slen;
              }
            }

            cf_new_range.push({ row: [CFr1, CFr2], column: [CFc1, CFc2] });
          }
        }
      }

      if (cf_new_range.length > 0) {
        const cf = _.clone(CFarr[i]);
        cf.cellrange = cf_new_range;

        newCFarr.push(cf);
      }
    }
  }

  const AFarr = file.luckysheet_alternateformat_save;
  const newAFarr = [];
  if (AFarr != null && AFarr.length > 0) {
    for (let i = 0; i < AFarr.length; i += 1) {
      let AFr1 = AFarr[i].cellrange.row[0];
      let AFr2 = AFarr[i].cellrange.row[1];
      let AFc1 = AFarr[i].cellrange.column[0];
      let AFc2 = AFarr[i].cellrange.column[1];

      if (type === "row") {
        if (!(AFr1 >= start && AFr2 <= end)) {
          const af = _.clone(AFarr[i]);

          if (AFr1 > end) {
            AFr1 -= slen;
            AFr2 -= slen;
          } else if (AFr1 < start) {
            if (AFr2 < start) {
            } else if (AFr2 <= end) {
              AFr2 = start - 1;
            } else {
              AFr2 -= slen;
            }
          } else {
            if (AFr2 > end) {
              AFr1 = start;
              AFr2 -= slen;
            }
          }

          af.cellrange = { row: [AFr1, AFr2], column: [AFc1, AFc2] };

          newAFarr.push(af);
        }
      } else if (type === "column") {
        if (!(AFc1 >= start && AFc2 <= end)) {
          const af = _.clone(AFarr[i]);

          if (AFc1 > end) {
            AFc1 -= slen;
            AFc2 -= slen;
          } else if (AFc1 < start) {
            if (AFc2 < start) {
            } else if (AFc2 <= end) {
              AFc2 = start - 1;
            } else {
              AFc2 -= slen;
            }
          } else {
            if (AFc2 > end) {
              AFc1 = start;
              AFc2 -= slen;
            }
          }

          af.cellrange = { row: [AFr1, AFr2], column: [AFc1, AFc2] };

          newAFarr.push(af);
        }
      }
    }
  }

  // frozen panes stay on the same rows/columns
  adjustFrozenForDelete(file, type, start, end);

  const { dataVerification } = file;
  const newDataVerification: any = {};
  if (dataVerification != null) {
    _.forEach(dataVerification, (v, key) => {
      const r = Number(key.split("_")[0]);
      const c = Number(key.split("_")[1]);
      const item = dataVerification[key];

      if (type === "row") {
        if (r < start) {
          newDataVerification[`${r}_${c}`] = item;
        } else if (r > end) {
          newDataVerification[`${r - slen}_${c}`] = item;
        }
      } else if (type === "column") {
        if (c < start) {
          newDataVerification[`${r}_${c}`] = item;
        } else if (c > end) {
          newDataVerification[`${r}_${c - slen}`] = item;
        }
      }
    });
  }

  const { hyperlink } = file;
  const newHyperlink: any = {};
  if (hyperlink != null) {
    _.forEach(hyperlink, (v, key) => {
      const r = Number(key.split("_")[0]);
      const c = Number(key.split("_")[1]);
      const item = hyperlink[key];

      if (type === "row") {
        if (r < start) {
          newHyperlink[`${r}_${c}`] = item;
        } else if (r > end) {
          newHyperlink[`${r - slen}_${c}`] = item;
        }
      } else if (type === "column") {
        if (c < start) {
          newHyperlink[`${r}_${c}`] = item;
        } else if (c > end) {
          newHyperlink[`${r}_${c - slen}`] = item;
        }
      }
    });
  }

  // oxlint-disable-next-line no-unused-vars -- legacy, kept for the commented-out rc payload
  let type1;
  if (type === "row") {
    type1 = "r";

    if (cfg.rowlen == null) {
      cfg.rowlen = {};
    }

    const rowlen_new: any = {};
    const rowReadOnly_new: Record<number, number> = {};
    _.forEach(cfg.rowlen, (v, rstr) => {
      const r = parseFloat(rstr);
      if (r < start) {
        rowlen_new[r] = cfg.rowlen![r];
      } else if (r > end) {
        rowlen_new[r - slen] = cfg.rowlen![r];
      }
    });
    _.forEach(cfg.rowReadOnly, (v, rstr) => {
      const r = parseFloat(rstr);
      if (r < start) {
        rowReadOnly_new[r] = cfg.rowReadOnly![r];
      } else if (r > end) {
        rowReadOnly_new[r - slen] = cfg.rowReadOnly![r];
      }
    });

    cfg.rowlen = rowlen_new;
    cfg.rowReadOnly = rowReadOnly_new;

    if (cfg.rowhidden == null) {
      cfg.rowhidden = {};
    }

    const rowhidden_new: any = {};
    _.forEach(cfg.rowhidden, (v, rstr) => {
      const r = parseFloat(rstr);
      if (r < start) {
        rowhidden_new[r] = cfg.rowhidden![r];
      } else if (r > end) {
        rowhidden_new[r - slen] = cfg.rowhidden![r];
      }
    });

    if (cfg.customHeight != null) {
      const customHeight_new: any = {};
      _.forEach(cfg.customHeight, (v, rstr) => {
        const r = parseFloat(rstr);
        if (r < start) {
          customHeight_new[r] = cfg.customHeight![r];
        } else if (r > end) {
          customHeight_new[r - slen] = cfg.customHeight![r];
        }
      });

      cfg.customHeight = customHeight_new;
    }

    cfg.rowhidden = rowhidden_new;

    if (cfg.borderInfo && cfg.borderInfo.length > 0) {
      const borderInfo = [];

      for (let i = 0; i < cfg.borderInfo.length; i += 1) {
        const { rangeType } = cfg.borderInfo[i];

        if (rangeType === "range") {
          const borderRange = cfg.borderInfo[i].range;

          const emptyRange = [];

          for (let j = 0; j < borderRange.length; j += 1) {
            let bd_r1 = borderRange[j].row[0];
            let bd_r2 = borderRange[j].row[1];

            for (let r = start; r <= end; r += 1) {
              if (r < borderRange[j].row[0]) {
                bd_r1 -= 1;
                bd_r2 -= 1;
              } else if (r <= borderRange[j].row[1]) {
                bd_r2 -= 1;
              }
            }

            if (bd_r2 >= bd_r1) {
              emptyRange.push({
                row: [bd_r1, bd_r2],
                column: borderRange[j].column,
              });
            }
          }

          if (emptyRange.length > 0) {
            const bd_obj = {
              rangeType: "range",
              borderType: cfg.borderInfo[i].borderType,
              style: cfg.borderInfo[i].style,
              color: cfg.borderInfo[i].color,
              range: emptyRange,
            };

            borderInfo.push(bd_obj);
          }
        } else if (rangeType === "cell") {
          const { row_index } = cfg.borderInfo[i].value;

          if (row_index < start) {
            borderInfo.push(cfg.borderInfo[i]);
          } else if (row_index > end) {
            cfg.borderInfo[i].value.row_index = row_index - (end - start + 1);
            borderInfo.push(cfg.borderInfo[i]);
          }
        }
      }

      cfg.borderInfo = borderInfo;
    }

    if (slen === d.length) {
      // a sheet always has rows: with all of them deleted it is empty
      const width = d[0].length;
      for (let r = 0; r < slen; r += 1) d[r] = _.times(width, () => null);
    } else {
      d.splice(start, slen);
    }

    file.row = d.length;
  } else {
    // eslint-disable-next-line @typescript-eslint/no-unused-vars
    type1 = "c";

    if (cfg.columnlen == null) {
      cfg.columnlen = {};
    }

    const columnlen_new: any = {};
    const columnReadOnly_new: any = {};
    _.forEach(cfg.columnlen, (v, cstr) => {
      const c = parseFloat(cstr);
      if (c < start) {
        columnlen_new[c] = cfg.columnlen![c];
      } else if (c > end) {
        columnlen_new[c - slen] = cfg.columnlen![c];
      }
    });
    _.forEach(cfg.colReadOnly, (v, cstr) => {
      const c = parseFloat(cstr);
      if (c < start) {
        columnReadOnly_new[c] = cfg.colReadOnly![c];
      } else if (c > end) {
        columnReadOnly_new[c - slen] = cfg.colReadOnly![c];
      }
    });

    cfg.columnlen = columnlen_new;
    cfg.colReadOnly = columnReadOnly_new;

    if (cfg.customWidth != null) {
      const customWidth_new: any = {};
      _.forEach(cfg.customWidth, (v, rstr) => {
        const r = parseFloat(rstr);
        if (r < start) {
          customWidth_new[r] = cfg.customWidth![r];
        } else if (r > end) {
          customWidth_new[r - slen] = cfg.customWidth![r];
        }
      });

      cfg.customWidth = customWidth_new;
    }
    cfg.colReadOnly = columnReadOnly_new;

    if (cfg.colhidden == null) {
      cfg.colhidden = {};
    }

    const colhidden_new: any = {};
    _.forEach(cfg.colhidden, (v, cstr) => {
      const c = parseFloat(cstr);
      if (c < start) {
        colhidden_new[c] = cfg.colhidden![c];
      } else if (c > end) {
        colhidden_new[c - slen] = cfg.colhidden![c];
      }
    });

    cfg.colhidden = colhidden_new;

    if (cfg.borderInfo && cfg.borderInfo.length > 0) {
      const borderInfo = [];

      for (let i = 0; i < cfg.borderInfo.length; i += 1) {
        const { rangeType } = cfg.borderInfo[i];

        if (rangeType === "range") {
          const borderRange = cfg.borderInfo[i].range;

          const emptyRange = [];

          for (let j = 0; j < borderRange.length; j += 1) {
            let bd_c1 = borderRange[j].column[0];
            let bd_c2 = borderRange[j].column[1];

            for (let c = start; c <= end; c += 1) {
              if (c < borderRange[j].column[0]) {
                bd_c1 -= 1;
                bd_c2 -= 1;
              } else if (c <= borderRange[j].column[1]) {
                bd_c2 -= 1;
              }
            }

            if (bd_c2 >= bd_c1) {
              emptyRange.push({
                row: borderRange[j].row,
                column: [bd_c1, bd_c2],
              });
            }
          }

          if (emptyRange.length > 0) {
            const bd_obj = {
              rangeType: "range",
              borderType: cfg.borderInfo[i].borderType,
              style: cfg.borderInfo[i].style,
              color: cfg.borderInfo[i].color,
              range: emptyRange,
            };

            borderInfo.push(bd_obj);
          }
        } else if (rangeType === "cell") {
          const { col_index } = cfg.borderInfo[i].value;

          if (col_index < start) {
            borderInfo.push(cfg.borderInfo[i]);
          } else if (col_index > end) {
            cfg.borderInfo[i].value.col_index = col_index - (end - start + 1);
            borderInfo.push(cfg.borderInfo[i]);
          }
        }
      }

      cfg.borderInfo = borderInfo;
    }

    const all = slen === d[0]?.length;
    for (let r = 0; r < d.length; r += 1) {
      if (all) d[r] = _.times(slen, () => null);
      else d[r].splice(start, slen);
    }

    file.column = d[0]?.length;
  }

  if (id === ctx.currentSheetId) ctx.luckysheet_select_save = undefined;

  file.data = d;
  file.config = cfg;
  file.calcChain = newCalcChain;
  if (newFilterObj != null) {
    file.filter = newFilterObj.filter ?? undefined;
    file.filter_select = newFilterObj.filter_select ?? undefined;
  }
  // rows are shown again when the filter that hid them went with its cells
  const kept = filterOwnedRows(file);
  file.advancedFilter?.hidden.forEach((r) => {
    kept[r] = 0;
  });
  released.forEach((r) => {
    if (cfg.rowhidden && kept[r] == null) delete cfg.rowhidden[r];
  });
  if (newFilterObj != null) syncLiveFilter(ctx, file);
  file.luckysheet_conditionformat_save = newCFarr;
  file.luckysheet_alternateformat_save = newAFarr;
  file.dataVerification = newDataVerification;
  file.hyperlink = newHyperlink;

  refreshLocalMergeData(merge_new, file);
  unmerged.forEach(({ r, c }) => {
    if (d[r]?.[c]?.mc) d[r][c] = _.omit(d[r][c], "mc") as Cell;
  });
  recalcAfterStructuralChange(ctx);

  if (file.id === ctx.currentSheetId) {
    ctx.config = cfg;
    // jfrefreshgrid_adRC(
    //   d,
    //   cfg,
    //   "delRC",
    //   { index: st, len: ed - st + 1, rc: type1 },
    //   newCalcChain,
    //   newFilterObj,
    //   newCFarr,
    //   newAFarr,
    //   newFreezen,
    //   newDataVerification,
    //   newHyperlink
    // );
  } else {
  }
  onSpillStructureChange(
    ctx,
    id,
    { type, insert: false, start, end },
    spillAnchors
  );
}

export function computeRowlenArr(ctx: Context, rowHeight: number, cfg: any) {
  const rowlenArr = [];
  let rh_height = 0;

  for (let i = 0; i < rowHeight; i += 1) {
    let rowlen = ctx.defaultrowlen;

    if (cfg.rowlen != null && cfg.rowlen[i] != null) {
      rowlen = cfg.rowlen[i];
    }

    if (cfg.rowhidden != null && cfg.rowhidden[i] != null) {
      rowlen = cfg.rowhidden[i];
      rowlenArr.push(rh_height);
      continue;
    } else {
      rh_height += rowlen + 1;
    }

    rowlenArr.push(rh_height);
  }

  return rowlenArr;
}

function setSelectionHidden(ctx: Context, type: string, hidden: boolean) {
  const selection = ctx.luckysheet_select_save;
  if (!selection) return "noMulti";
  if (
    ctx.allowEdit === false ||
    !checkProtection(ctx, type === "row" ? "formatRows" : "formatColumns")
  ) {
    return "protected";
  }
  // Unhide shows what was hidden by hand, not what a filter hides (Excel)
  const filtered = type === "row" ? rowsHiddenByFilter(ctx) : () => false;
  const key = type === "row" ? "rowhidden" : "colhidden";
  const map = ctx.config[key] ?? {};
  selection.forEach((range) => {
    const [start, end] = type === "row" ? range.row : range.column;
    for (let i = start; i <= end; i += 1) {
      if (hidden) map[i] = 0;
      else if (!filtered(i)) delete map[i];
    }
  });
  ctx.config[key] = map;
  const index = getSheetIndex(ctx, ctx.currentSheetId) as number;
  ctx.luckysheetfile[index].config = ctx.config;
  return "";
}

/** Hides the selected rows or columns; they stay selected, like in Excel. */
export function hideSelected(ctx: Context, type: string) {
  return setSelectionHidden(ctx, type, true);
}

export function showSelected(ctx: Context, type: string) {
  return setSelectionHidden(ctx, type, false);
}

/** Whether the active cell is in a hidden row or column. */
export function isShowHidenCR(ctx: Context): boolean {
  const active = _.last(ctx.luckysheet_select_save);
  if (!active) return false;
  const { rowhidden, colhidden } = ctx.config;
  return (
    rowhidden?.[active.row_focus ?? active.row[0]] != null ||
    colhidden?.[active.column_focus ?? active.column[0]] != null
  );
}

export function hideCRCount(ctx: Context, type: string): number {
  let count = 1;
  if (!ctx.luckysheet_select_save) return 0;
  const section = ctx.luckysheet_select_save[0];
  const rowhidden = ctx.config.rowhidden ?? {};
  const colhidden = ctx.config.colhidden ?? {};
  if (type === "ArrowUp" || type === "ArrowDown") {
    const rowArr = Object.keys(rowhidden);
    if (type === "ArrowUp") {
      let row = section.row[0] - 1;
      const rowIndex = rowArr.indexOf(row.toString());
      for (let i = rowIndex; i >= 0; i -= 1) {
        if (parseInt(rowArr[i], 10) === row) {
          count += 1;
          row -= 1;
        } else {
          return count;
        }
      }
    } else {
      let row = section.row[0] + 1;
      const rowIndex = rowArr.indexOf(`${row}`);
      for (let i = rowIndex; i < rowArr.length; i += 1) {
        if (parseInt(rowArr[i], 10) === row) {
          count += 1;
          row += 1;
        } else {
          return count;
        }
      }
    }
  } else if (type === "ArrowLeft" || type === "ArrowRight") {
    const columnArr = Object.keys(colhidden);
    if (type === "ArrowLeft") {
      let column = section.column[0] - 1;
      const columnIndex = columnArr.indexOf(column.toString());
      for (let i = columnIndex; i >= 0; i -= 1) {
        if (parseInt(columnArr[i], 10) === column) {
          count += 1;
          column -= 1;
        } else {
          return count;
        }
      }
    } else {
      let column = section.column[0] + 1;
      const columnIndex = columnArr.indexOf(`${column}`);
      for (let i = columnIndex; i < columnArr.length; i += 1) {
        if (parseInt(columnArr[i], 10) === column) {
          count += 1;
          column += 1;
        } else {
          return count;
        }
      }
    }
  }

  return count;
}
