import _ from "lodash";
import { cancelPaintModel } from "..";
import { Context } from "../context";
import { copy, selectIsOverlap } from "../modules/selection";
import { hasPartMC } from "../modules/validation";

/**
 * Copies the selection. Returns false, and keeps the last copy, when it can
 * not be copied (parts of merged cells, areas that do not line up).
 */
export function handleCopy(ctx: Context): boolean {
  // if (imageCtrl.currentImgId != null) {
  //   imageCtrl.copyImgItem(event);
  //   return;
  // }

  if (ctx.luckysheetPaintModelOn) {
    cancelPaintModel(ctx);
  }

  const selection = ctx.luckysheet_select_save;
  if (!selection || _.isEmpty(selection)) {
    return false;
  }

  if (ctx.config.merge != null) {
    let has_PartMC = false;

    for (let s = 0; s < selection.length; s += 1) {
      const r1 = selection[s].row[0];
      const r2 = selection[s].row[1];
      const c1 = selection[s].column[0];
      const c2 = selection[s].column[1];

      has_PartMC = hasPartMC(ctx, ctx.config, r1, r2, c1, c2);

      if (has_PartMC) {
        break;
      }
    }

    if (has_PartMC) {
      // if (isEditMode()) {
      //   alert(locale_drag.noMerge);
      // } else {
      //   tooltip.info(locale_drag.noMerge, "");
      // }
      return false;
    }
  }

  if (selection.length > 1) {
    let isSameRow = true;
    const str_r = selection[0].row[0];
    const end_r = selection[0].row[1];
    let isSameCol = true;
    const str_c = selection[0].column[0];
    const end_c = selection[0].column[1];

    for (let s = 1; s < selection.length; s += 1) {
      if (selection[s].row[0] !== str_r || selection[s].row[1] !== end_r) {
        isSameRow = false;
      }
      if (
        selection[s].column[0] !== str_c ||
        selection[s].column[1] !== end_c
      ) {
        isSameCol = false;
      }
    }

    if ((!isSameRow && !isSameCol) || selectIsOverlap(ctx)) {
      // if (isEditMode()) {
      //   alert(locale_drag.noMulti);
      // } else {
      //   tooltip.info(locale_drag.noMulti, "");
      // }
      return false;
    }
  }

  copy(ctx);

  ctx.luckysheet_paste_iscut = false;
  return true;
}
