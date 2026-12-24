import _ from "lodash";
import { Context } from "../context";
import { Cell, CellMatrix, CellStyle } from "../types";
import { getCellValue, getFontStyleByCell } from "./cell";
import { selectTextContent, selectTextContentCross } from "./cursor";
import { escapeHtml } from "../utils";

export const attrToCssName = {
  bl: "font-weight",
  it: "font-style",
  ff: "font-family",
  fs: "font-size",
  fc: "color",
  cl: "text-decoration",
  un: "border-bottom",
};

export const inlineStyleAffectAttribute = {
  bl: 1,
  it: 1,
  ff: 1,
  cl: 1,
  un: 1,
  fs: 1,
  fc: 1,
};

export const inlineStyleAffectCssName = {
  "font-weight": 1,
  "font-style": 1,
  "font-family": 1,
  "text-decoration": 1,
  "border-bottom": 1,
  "font-size": 1,
  color: 1,
};

export function isInlineStringCell(cell: any): boolean {
  return cell?.ct?.t === "inlineStr" && (cell?.ct?.s?.length ?? 0) > 0;
}

export function isInlineStringCT(ct: any): boolean {
  return ct?.t === "inlineStr" && (ct?.s?.length ?? 0) > 0;
}

export function getInlineStringNoStyle(r: number, c: number, data: CellMatrix) {
  const ct = getCellValue(r, c, data, "ct");
  if (isInlineStringCT(ct)) {
    const strings = ct.s;
    let value = "";
    for (let i = 0; i < strings.length; i += 1) {
      const strObj = strings[i];
      if (strObj.v) {
        value += strObj.v;
      }
    }
    return value;
  }
  return "";
}

export function convertCssToStyleList(cssText: string, originCell: Cell) {
  if (_.isEmpty(cssText)) {
    return {};
  }
  const cssTextArray = cssText.split(";");

  const styleList: CellStyle = {
    // ff: locale_fontarray[0], // font family
    fc: originCell.fc || "#000000", // font color
    fs: originCell.fs || 10, // font size
    cl: originCell.cl || 0, // strike
    un: originCell.un || 0, // underline
    bl: originCell.bl || 0, // blod
    it: originCell.it || 0, // italic
    ff: originCell.ff || 0, // font family
  };
  cssTextArray.forEach((s) => {
    s = s.toLowerCase();
    const key = _.trim(s.substring(0, s.indexOf(":")));
    const value = _.trim(s.substring(s.indexOf(":") + 1));
    if (key === "font-weight") {
      if (value === "bold") {
        styleList.bl = 1;
      }
    }

    if (key === "font-style") {
      if (value === "italic") {
        styleList.it = 1;
      }
    }

    // if (key === "font-family") {
    //   const ff = locale_fontjson[value];
    //   if (ff === null) {
    //     styleList.ff = value;
    //   } else {
    //     styleList.ff = ff;
    //   }
    // }

    if (key === "font-size") {
      styleList.fs = parseInt(value, 10);
    }

    if (key === "color") {
      styleList.fc = value;
    }

    if (key === "text-decoration") {
      styleList.cl = 1;
    }

    if (key === "border-bottom") {
      styleList.un = 1;
    }

    if (key === "lucky-strike") {
      styleList.cl = Number(value);
    }

    if (key === "lucky-underline") {
      styleList.un = Number(value);
    }
  });

  return styleList;
}

export function convertSpanToShareString(
  // eslint-disable-next-line no-undef
  $dom: NodeListOf<HTMLSpanElement>,
  originCell: Cell
) {
  const styles: CellStyle[] = [];
  let preStyleList: Cell;
  let preStyleListString = null;
  for (let i = 0; i < $dom.length; i += 1) {
    const span = $dom[i];
    const styleList = convertCssToStyleList(
      span.style.cssText,
      originCell
    ) as Cell;

    const curStyleListString = JSON.stringify(styleList);
    // let v = span.innerHTML;
    let v = span.innerText;
    v = v.replace(/\n/g, "\r\n");
    if (i === $dom.length - 1) {
      if (v.endsWith("\r\n") && !v.endsWith("\r\n\r\n")) {
        v = v.slice(0, v.length - 2);
      }
    }

    if (curStyleListString === preStyleListString) {
      preStyleList!.v += v;
    } else {
      styleList.v = v;
      styles.push(styleList);

      preStyleListString = curStyleListString;
      preStyleList = styleList;
    }
  }
  return styles;
}

export function updateInlineStringFormatOutside(
  cell: Cell,
  key: string,
  value: any
) {
  if (_.isNil(cell.ct)) {
    return;
  }
  const { s } = cell.ct;
  if (_.isNil(s)) {
    return;
  }
  for (let i = 0; i < s.length; i += 1) {
    const item = s[i];
    item[key] = value;
  }
}

function getClassWithcss(cssText: string, ukey: string) {
  const cssTextArray = cssText.split(";");
  if (ukey == null || ukey.length === 0) {
    return cssText;
  }
  if (cssText.indexOf(ukey) > -1) {
    for (let i = 0; i < cssTextArray.length; i += 1) {
      let s = cssTextArray[i];
      s = s.toLowerCase();
      const key = _.trim(s.substring(0, s.indexOf(":")));
      const value = _.trim(s.substring(s.indexOf(":") + 1));
      if (key === ukey) {
        return value;
      }
    }
  }

  return "";
}

function upsetClassWithCss(cssText: string, ukey: string, uvalue: any) {
  const cssTextArray = cssText.split(";");
  let newCss = "";
  if (ukey == null || ukey.length === 0) {
    return cssText;
  }
  if (cssText.indexOf(ukey) > -1) {
    for (let i = 0; i < cssTextArray.length; i += 1) {
      let s = cssTextArray[i];
      s = s.toLowerCase();
      const key = _.trim(s.substring(0, s.indexOf(":")));
      const value = _.trim(s.substring(s.indexOf(":") + 1));
      if (key === ukey) {
        newCss += `${key}:${uvalue};`;
      } else if (key.length > 0) {
        newCss += `${key}:${value};`;
      }
    }
  } else if (ukey.length > 0) {
    cssText += `${ukey}:${uvalue};`;
    newCss = cssText;
  }

  return newCss;
}

function removeClassWidthCss(cssText: string, ukey: string) {
  const cssTextArray = cssText.split(";");
  let newCss = "";
  const oUkey = ukey;
  if (ukey == null || ukey.length === 0) {
    return cssText;
  }
  if (ukey in attrToCssName) {
    // @ts-ignore
    ukey = attrToCssName[ukey];
  }
  if (cssText.indexOf(ukey) > -1) {
    for (let i = 0; i < cssTextArray.length; i += 1) {
      let s = cssTextArray[i];
      s = s.toLowerCase();
      const key = _.trim(s.substring(0, s.indexOf(":")));
      const value = _.trim(s.substring(s.indexOf(":") + 1));
      if (
        key === ukey ||
        (oUkey === "cl" && key === "lucky-strike") ||
        (oUkey === "un" && key === "lucky-underline")
      ) {
        continue;
      } else if (key.length > 0) {
        newCss += `${key}:${value};`;
      }
    }
  } else {
    newCss = cssText;
  }

  return newCss;
}

function getCssText(cssText: string, attr: keyof Cell, value: any) {
  const styleObj: any = {};
  styleObj[attr] = value;
  if (attr === "un") {
    let fontColor = getClassWithcss(cssText, "color");
    if (fontColor === "") {
      fontColor = "#000000";
    }
    let fs = getClassWithcss(cssText, "font-size");
    if (fs === "") {
      fs = "11";
    }
    styleObj._fontSize = Number(fs);
    styleObj._color = fontColor;
  }
  const s = getFontStyleByCell(styleObj, undefined, undefined, false);
  const ukey = _.kebabCase(Object.keys(s)[0]);
  const uvalue = Object.values(s)[0];
  // let cssText = span.style.cssText;
  cssText = removeClassWidthCss(cssText, attr);

  cssText = upsetClassWithCss(cssText, ukey, uvalue);

  return cssText;
}

function extendCssText(origin: string, cover: string, isLimit = true) {
  const originArray = origin.split(";");
  const coverArray = cover.split(";");
  let newCss = "";

  const addKeyList: any = {};
  for (let i = 0; i < originArray.length; i += 1) {
    let so = originArray[i];
    let isAdd = true;
    so = so.toLowerCase();
    const okey = _.trim(so.substring(0, so.indexOf(":")));

    if (okey === "font-size") {
      continue;
    }

    const ovalue = _.trim(so.substring(so.indexOf(":") + 1));

    if (isLimit) {
      if (!(okey in inlineStyleAffectCssName)) {
        continue;
      }
    }

    for (let a = 0; a < coverArray.length; a += 1) {
      let sc = coverArray[a];
      sc = sc.toLowerCase();
      const ckey = _.trim(sc.substring(0, sc.indexOf(":")));
      const cvalue = _.trim(sc.substring(sc.indexOf(":") + 1));

      if (okey === ckey) {
        newCss += `${ckey}:${cvalue};`;
        isAdd = false;
        continue;
      }
    }

    if (isAdd) {
      newCss += `${okey}:${ovalue};`;
    }

    addKeyList[okey] = 1;
  }

  for (let a = 0; a < coverArray.length; a += 1) {
    let sc = coverArray[a];
    sc = sc.toLowerCase();
    const ckey = _.trim(sc.substring(0, sc.indexOf(":")));
    const cvalue = _.trim(sc.substring(sc.indexOf(":") + 1));

    if (isLimit) {
      if (!(ckey in inlineStyleAffectCssName)) {
        continue;
      }
    }

    if (!(ckey in addKeyList)) {
      newCss += `${ckey}:${cvalue};`;
    }
  }

  return newCss;
}

function spanHtml(cssText: string, text: string) {
  return `<span style="${escapeHtml(cssText)}">${escapeHtml(text)}</span>`;
}

/** The text of `root` before and after a point inside it. */
function splitTextAt(root: Node, container: Node, offset: number) {
  const range = document.createRange();
  range.selectNodeContents(root);
  range.setEnd(container, offset);
  const at = range.toString().length;
  const text = root.textContent ?? "";
  return [text.slice(0, at), text.slice(at)];
}

export function updateInlineStringFormat(
  ctx: Context,
  cell: Cell,
  attr: keyof Cell,
  value: any,
  cellInput: HTMLDivElement
) {
  // let s = ctx.inlineStringEditCache;
  const w = window.getSelection();
  if (!w) return;
  if (w.rangeCount === 0) return;

  const range = w.getRangeAt(0);

  const $textEditor = cellInput;

  if (range.collapsed === true) {
    return;
  }

  const { endContainer } = range;
  const { startContainer } = range;
  const { endOffset } = range;
  const { startOffset } = range;

  if ($textEditor) {
    if (startContainer === endContainer) {
      const span = startContainer.parentNode as HTMLElement | null;
      let spanIndex: number;
      let inherit = false;

      const fullContent = $textEditor.innerHTML;
      if (fullContent.substring(0, 5) !== "<span") {
        inherit = true;
      }

      if (span) {
        const [left, rest] = splitTextAt(span, startContainer, startOffset);
        const [, right] = splitTextAt(span, endContainer, endOffset);
        const mid = rest.slice(0, rest.length - right.length);

        let cont = "";
        if (left !== "") {
          let { cssText } = span.style;
          if (inherit) {
            const box = span.closest(
              "#luckysheet-input-box"
            ) as HTMLElement | null;
            if (box != null) {
              cssText = extendCssText(box.style.cssText, cssText);
            }
          }
          cont += spanHtml(cssText, left);
        }

        if (mid !== "") {
          let cssText = getCssText(span.style.cssText, attr, value);

          if (inherit) {
            const box = span.closest(
              "#luckysheet-input-box"
            ) as HTMLElement | null;
            if (box != null) {
              cssText = extendCssText(box.style.cssText, cssText);
            }
          }

          cont += spanHtml(cssText, mid);
        }

        if (right !== "") {
          let { cssText } = span.style;
          if (inherit) {
            const box = span.closest(
              "#luckysheet-input-box"
            ) as HTMLElement | null;
            if (box != null) {
              cssText = extendCssText(box.style.cssText, cssText);
            }
          }
          cont += spanHtml(cssText, right);
        }

        if (startContainer.parentElement?.tagName === "SPAN") {
          spanIndex = _.indexOf($textEditor.querySelectorAll("span"), span);
          span.outerHTML = cont;
        } else {
          spanIndex = 0;
          span.innerHTML = cont;
        }

        let seletedNodeIndex = 0;
        if (left === "") {
          seletedNodeIndex = spanIndex;
        } else {
          seletedNodeIndex = spanIndex + 1;
        }

        selectTextContent(
          $textEditor.querySelectorAll("span")[seletedNodeIndex]
        );
      }
    } else {
      if (
        startContainer.parentElement?.tagName === "SPAN" &&
        endContainer.parentElement?.tagName === "SPAN"
      ) {
        const startSpan = startContainer.parentNode as HTMLElement | null;
        const endSpan = endContainer.parentNode as HTMLElement | null;
        const allSpans = $textEditor.querySelectorAll("span");

        const startSpanIndex = _.indexOf(allSpans, startSpan);
        const endSpanIndex = _.indexOf(allSpans, endSpan);

        const [sleft, sright] = splitTextAt(
          startSpan!,
          startContainer,
          startOffset
        );
        const [eleft, eright] = splitTextAt(endSpan!, endContainer, endOffset);
        let spans = $textEditor.querySelectorAll("span");
        // const replaceSpans = spans.slice(startSpanIndex, endSpanIndex + 1);
        let cont = "";
        for (let i = 0; i < startSpanIndex; i += 1) {
          const span = spans[i];
          cont += spanHtml(span.style.cssText, span.textContent ?? "");
        }
        if (sleft !== "") {
          cont += spanHtml(startSpan!.style.cssText, sleft);
        }

        if (sright !== "") {
          const cssText = getCssText(startSpan!.style.cssText, attr, value);
          cont += spanHtml(cssText, sright);
        }

        if (startSpanIndex < endSpanIndex) {
          for (let i = startSpanIndex + 1; i < endSpanIndex; i += 1) {
            const span = spans[i];
            const cssText = getCssText(span.style.cssText, attr, value);
            cont += spanHtml(cssText, span.textContent ?? "");
          }
        }

        if (eleft !== "") {
          const cssText = getCssText(endSpan!.style.cssText, attr, value);
          cont += spanHtml(cssText, eleft);
        }

        if (eright !== "") {
          cont += spanHtml(endSpan!.style.cssText, eright);
        }

        for (let i = endSpanIndex + 1; i < spans.length; i += 1) {
          const span = spans[i];
          cont += spanHtml(span.style.cssText, span.textContent ?? "");
        }

        $textEditor.innerHTML = cont;

        // console.log(replaceSpans, cont);
        // replaceSpans.replaceWith(cont);

        let startSeletedNodeIndex;
        let endSeletedNodeIndex;
        if (sleft === "") {
          startSeletedNodeIndex = startSpanIndex;
          endSeletedNodeIndex = endSpanIndex;
        } else {
          startSeletedNodeIndex = startSpanIndex + 1;
          endSeletedNodeIndex = endSpanIndex + 1;
        }

        spans = $textEditor.querySelectorAll("span");

        selectTextContentCross(
          spans[startSeletedNodeIndex],
          spans[endSeletedNodeIndex]
        );
      }
    }
  }
}
