// Functions that depend on the host: INFO, IMAGE and AREAS.
// See ./index.js for the calling convention.
//
// * INFO answers with fixed values describing a web host.
// * IMAGE returns an image value (../helper/image.js) that the host draws in
//   the cell; its text form is the alt text. Only http(s) and data:image
//   sources are accepted.
// * AREAS is evaluated by the evaluator (it counts the areas of unions);
//   this value-only fallback, reached only through a host override that
//   declines, counts any argument as one area.

import { ERROR_NOT_AVAILABLE, ERROR_VALUE } from "../error";
import { broadcast } from "../helper/array";
import { createImageValue, isAllowedImageSource } from "../helper/image";
import { fail, isBlank, toErrorValue, toNumber, toText } from "../helper/value";

function scalarOf(v) {
  const x = Array.isArray(v) ? v.flat(Infinity)[0] : v;
  if (x instanceof Error) throw x;
  return x;
}

function optNumber(v, defaultValue) {
  const x = scalarOf(v);
  return isBlank(x) ? defaultValue : toNumber(x);
}

/* -------------------------------------------------------------------------- */
/* INFO                                                                       */
/* -------------------------------------------------------------------------- */

const INFO_VALUES = {
  directory: "/",
  numfile: 1,
  origin: "$A:$A$1",
  osversion: "Web",
  recalc: "Automatic",
  release: "16.0",
  system: "pcdos",
};

// Microsoft, INFO function: these now return #N/A.
const NO_LONGER_ANSWERED = new Set(["memavail", "memused", "totmem"]);

function INFO(type) {
  if (type === undefined) fail(ERROR_VALUE);
  const key = toText(scalarOf(type)).toLowerCase();
  if (NO_LONGER_ANSWERED.has(key)) fail(ERROR_NOT_AVAILABLE);
  if (!Object.hasOwn(INFO_VALUES, key)) fail(ERROR_VALUE);
  return INFO_VALUES[key];
}

/* -------------------------------------------------------------------------- */
/* IMAGE / AREAS                                                              */
/* -------------------------------------------------------------------------- */

// IMAGE(source, [alt_text], [sizing], [height], [width]): an image value
// (../helper/image.js). Lifted over array arguments, so =IMAGE(A1:A3) spills
// one picture per source.
function imageOf(source, altText, sizing, height, width) {
  const src = scalarOf(source);
  if (typeof src !== "string" || !isAllowedImageSource(src)) fail(ERROR_VALUE);
  const alt =
    altText === undefined || altText === null ? "" : toText(scalarOf(altText));
  const s = scalarOf(sizing);
  const mode = s === undefined || s === null || s === "" ? 0 : toNumber(s);
  if (!Number.isInteger(mode) || mode < 0 || mode > 3) fail(ERROR_VALUE);
  const props = { src: src.trim(), alt, sizing: mode };
  if (mode === 3) {
    const h = optNumber(height, null);
    const w = optNumber(width, null);
    if (h === null && w === null) fail(ERROR_VALUE);
    if ((h !== null && !(h > 0)) || (w !== null && !(w > 0))) {
      fail(ERROR_VALUE);
    }
    if (h !== null) props.h = h;
    if (w !== null) props.w = w;
  }
  return createImageValue(props);
}

function IMAGE(...args) {
  if (args[0] === undefined || args.length > 5) fail(ERROR_VALUE);
  if (!args.some(Array.isArray)) return imageOf(...args);
  return broadcast(args, (...scalars) => {
    try {
      return imageOf(...scalars);
    } catch (e) {
      return toErrorValue(e);
    }
  });
}

function AREAS(reference) {
  if (reference === undefined) fail(ERROR_VALUE);
  return 1;
}

export default { INFO, IMAGE, AREAS };
