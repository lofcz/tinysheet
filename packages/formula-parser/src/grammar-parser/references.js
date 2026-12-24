/**
 * Static reference extraction from a formula AST (for dependency tracking).
 */
import { bindingName, isReferenceNode } from "./ast";
import { referenceInfo, sizedRect } from "./evaluator";
import { sizedByRange } from "./function-traits";

// A reference without a sheet is on the sheet of the formula. Its operator
// has a value only when the other operand is on that sheet too, so the two
// count as one sheet here.
function sameSheet(a, b) {
  return (
    a == null ||
    b == null ||
    String(a).toUpperCase() === String(b).toUpperCase()
  );
}

// Bounding box of reference descriptors on one sheet (-1 = whole span).
function boundingInfo(infos) {
  const first = infos[0];
  const box = { ...first };
  const named = infos.find((info) => info.sheetName != null);

  if (named) {
    box.sheetName = named.sheetName;
  }

  for (let i = 1; i < infos.length; i++) {
    const info = infos[i];

    if (
      first.endSheetName ||
      info.endSheetName ||
      !sameSheet(box.sheetName, info.sheetName)
    ) {
      return null;
    }
    if (box.startRow === -1 || info.startRow === -1) {
      box.startRow = -1;
      box.endRow = -1;
    } else {
      box.startRow = Math.min(box.startRow, info.startRow);
      box.endRow = Math.max(box.endRow, info.endRow);
    }
    if (box.startColumn === -1 || info.startColumn === -1) {
      box.startColumn = -1;
      box.endColumn = -1;
    } else {
      box.startColumn = Math.min(box.startColumn, info.startColumn);
      box.endColumn = Math.max(box.endColumn, info.endColumn);
    }
  }

  return box;
}

// A1:INDEX(B:B,5) spans the bounding box of the references it is built
// from, which a dependency tracker must watch as a whole. A chain
// (A1:B2:C3) nests to the left and is walked from its first operand, each
// step extending the box so far.
function walkRange(node, bound, out) {
  const operands = [];

  while (node.type === "rangeRef") {
    operands.push(node.right);
    node = node.left;
  }
  operands.push(node);
  let box = null;
  let count = 0;

  for (let i = operands.length - 1; i >= 0; i--) {
    const inner = [];

    walk(operands[i], bound, inner);
    inner.forEach((info) => out.push(info));
    if (count > 0 && box === null) {
      continue;
    }
    count += inner.length;
    if (inner.length > 0) {
      box = boundingInfo(box ? [box, ...inner] : inner);
    }
    if (i < operands.length - 1 && count > 1 && box) {
      out.push(box);
    }
  }
}

function walk(node, bound, out) {
  if (!node || typeof node !== "object") {
    return;
  }
  switch (node.type) {
    case "cell":
      if (!(node.key && bound.has(node.key))) {
        out.push(referenceInfo(node.rect));
      }
      break;
    case "range":
    case "wholeRange":
      out.push(referenceInfo(node.rect));
      break;
    case "sheetSpan":
      out.push({
        ...referenceInfo(node.target.rect),
        sheetName: node.sheetName,
        endSheetName: node.endSheetName,
      });
      break;
    case "binary":
    case "intersect":
      walk(node.left, bound, out);
      walk(node.right, bound, out);
      break;
    case "union":
      node.items.forEach((item) => walk(item, bound, out));
      break;
    case "rangeRef":
      walkRange(node, bound, out);
      break;
    case "negate":
    case "plus":
    case "percent":
    case "implicit":
    case "spill":
      walk(node.value, bound, out);
      break;
    case "invoke":
      walk(node.callee, bound, out);
      node.args.forEach((arg) => walk(arg, bound, out));
      break;
    case "call": {
      const { key, args } = node;

      if ((key === "LET" || key === "LAMBDA") && args.length > 0) {
        const inner = new Set(bound);

        if (key === "LET") {
          for (let i = 0; i + 1 < args.length; i += 2) {
            walk(args[i + 1], inner, out);
            const name = bindingName(args[i]);

            if (name) {
              inner.add(name);
            }
          }
          walk(args[args.length - 1], inner, out);
        } else {
          args.slice(0, -1).forEach((arg) => {
            const name = bindingName(arg, true);

            if (name) {
              inner.add(name);
            }
          });
          walk(args[args.length - 1], inner, out);
        }
        break;
      }
      args.forEach((arg) => walk(arg, bound, out));
      // SUMIF(A1:A9,1,C1) reads C1:C9
      if (
        sizedByRange(key) &&
        args.length === 3 &&
        isReferenceNode(args[0]) &&
        isReferenceNode(args[2])
      ) {
        out.push(referenceInfo(sizedRect(args[2].rect, args[0].rect)));
      }
      break;
    }
    default:
      break;
  }
}

/**
 * @param {Object} ast
 * @returns {Array} Reference descriptors in source order.
 */
export function collectReferences(ast) {
  const out = [];

  walk(ast, new Set(), out);

  return out;
}
