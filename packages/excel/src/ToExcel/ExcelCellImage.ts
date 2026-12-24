import type { SheetExportContext } from "./buildWorkbook";
import {
  cellAddress,
  textLiteral,
  toExcelFormula,
} from "../common/formulaText";
import { pictureId, pictureOf } from "./ExcelImage";
import { drawCellSvgs } from "./svgPictures";
import { isWritableFormula } from "./writableFormula";
import { xmlText } from "./xlsxParts";

export function writeCellImages(ctx: SheetExportContext) {
  const { data, worksheet } = ctx;
  for (let r = 0; r < data.length; r += 1) {
    const row = data[r];
    if (!row) continue;
    for (let c = 0; c < row.length; c += 1) {
      const cell = row[c];
      const img = cell?.img;
      if (!img || typeof img.src !== "string") continue;
      const { mc } = cell!;
      if (mc && (mc.r !== r || mc.c !== c)) continue;
      if (cell!.f != null && String(cell!.f).trim() !== "") {
        // Excel draws IMAGE() results once it recalculates
        ctx.workbook.fullCalcOnLoad = true;
        continue;
      }
      const alt = img.alt == null ? "" : xmlText(String(img.alt));
      const target = worksheet.getCell(cellAddress(r, c));
      if (/^data:/i.test(img.src)) {
        const image = pictureOf(ctx.workbook, img.src);
        if (!image) continue;
        if (image.extension === "svg") drawCellSvgs(ctx.post);
        worksheet.addCellImage(
          pictureId(ctx.workbook, image),
          cellAddress(r, c),
          alt
        );
      } else {
        const args = [textLiteral(xmlText(img.src))];
        if (alt || (img.sizing && img.sizing !== 0))
          args.push(textLiteral(alt));
        if (img.sizing) {
          args.push(String(img.sizing));
          if (img.sizing === 3)
            args.push(String(img.h ?? ""), String(img.w ?? ""));
        }
        const { formula } = toExcelFormula(`=IMAGE(${args.join(",")})`);
        if (!isWritableFormula(formula)) continue;
        target.value = { formula, result: alt } as any;
        ctx.workbook.fullCalcOnLoad = true;
      }
    }
  }
}
