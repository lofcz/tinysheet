// GROUPBY and PIVOTBY. See ./index.js for the calling convention.
//
// GROUPBY(row_fields, values, function, [field_headers], [total_depth],
//         [sort_order], [filter_array], [field_relationship])
// PIVOTBY(row_fields, col_fields, values, function, [field_headers],
//         [row_total_depth], [row_sort_order], [col_total_depth],
//         [col_sort_order], [filter_array], [relative_to])
//
// `function` is a LAMBDA (one argument: the group's values as a column; two
// arguments: the group's values and the values it is relative to, as
// PERCENTOF expects), an eta-reduced function (a LAMBDA with a
// `functionName`, see ./eta.js) or the function name as text ("SUM"). A row of
// functions computes several columns, a column of functions several rows with
// the name of the function behind the row labels. A second row (column) of
// texts holds a label for each function.
//
// Implemented semantics (Microsoft documentation, plus decisions where the
// documentation is silent):
// * field_headers: omitted = automatic (headers assumed when the first
//   value is text and the second is a number; they are shown with several
//   functions), 0 no, 1 yes but hidden, 2 no but generated ("Row Field 1",
//   "Col Field 1", "Value 1"), 3 yes and shown.
// * Several functions always add a header row with the function names, above
//   the names of the values. The names of the column fields of PIVOTBY are
//   the first row.
//   Value columns are ordered function-major (f1:v1, f1:v2, f2:v1, ...).
// * total_depth: omitted/1 grand total, 0 none, 2+ grand total and
//   subtotals down to that depth, negative = totals above their rows.
//   The total row is labelled "Total", with subtotals "Grand Total";
//   subtotal rows show their group's labels and leave deeper fields blank.
//   A depth beyond the number of fields is #VALUE!.
// * PIVOTBY without row_fields or col_fields has no such labels.
// * sort_order: column numbers counted over the row fields then the value
//   columns, negative for descending; a vector gives several keys. In
//   hierarchy mode each level is sorted within its parent and a value column
//   sorts a group by its (sub)total. Default: ascending by the fields.
//   Grouping and sorting are case-insensitive (numbers < text < logicals,
//   blanks last); a group is labelled with its first occurrence.
// * filter_array: booleans, one per data row.
// * field_relationship: 0 hierarchy (default), 1 table (no subtotals).
// * PIVOTBY relative_to (two-argument functions): 0 column total
//   (default), 1 row total, 2 grand total, 3 parent column total, 4 parent
//   row total. GROUPBY passes the whole (filtered) value column.
// * An aggregation that returns an error keeps the error in its cell; empty
//   PIVOTBY intersections are "", as are labels left out; no data left → #CALC!.

import { ERROR_CALC, ERROR_DIV_ZERO, ERROR_NUM, ERROR_VALUE } from "../error";
import {
  compare,
  isErrorString,
  toBoolean,
  toErrorValue,
  toNumber,
} from "../helper/value";
import { isLambda } from "./lambda";
import { functionByName } from "./eta";

function fail(code) {
  throw new Error(code);
}

function isBlank(v) {
  return v === null || v === undefined;
}

function throwIfError(v) {
  if (v instanceof Error) throw v;
  return v;
}

function grid(value) {
  throwIfError(value);
  if (!Array.isArray(value)) return [[value]];
  if (value.length === 0) return [[]];
  if (!Array.isArray(value[0])) return [value];
  return value;
}

/* -------------------------------------------------------------------------- */
/* Aggregation functions                                                      */
/* -------------------------------------------------------------------------- */

function toElement(value) {
  if (Array.isArray(value)) {
    const g = grid(value);
    if (g.length === 1 && g[0].length === 1) return g[0][0];
    return toErrorValue(ERROR_CALC);
  }
  if (isLambda(value)) return toErrorValue(ERROR_CALC);
  if (isBlank(value)) return 0;
  return value;
}

const totals = new WeakMap();

/** PERCENTOF, adding up the values shared by all groups only once. */
function percentOf(subset, all) {
  const sum = functionByName("SUM");
  const part = sum(subset);
  if (!totals.has(all)) totals.set(all, sum(all));
  const total = totals.get(all);
  if (total === 0) fail(ERROR_DIV_ZERO);
  return part / total;
}

function aggregatorFrom(item) {
  const named = isLambda(item) ? item.functionName : item;
  if (typeof named === "string" && named.trim().toUpperCase() === "PERCENTOF") {
    return { name: "PERCENTOF", twoArgs: true, call: percentOf };
  }
  if (isLambda(item)) {
    const twoArgs = item.params.length >= 2;
    return {
      name: item.functionName || "LAMBDA",
      twoArgs,
      call: (subset, all) => (twoArgs ? item(subset, all) : item(subset)),
    };
  }
  if (typeof item === "string") {
    const fn = functionByName(item);
    if (!fn) return null;
    const name = item.trim().toUpperCase();
    return { name, twoArgs: false, call: (subset) => fn(subset) };
  }
  return null;
}

/** Functions with a label each: [[SUM, AVERAGE], ["Total", "Mean"]]. */
function labelled([first, second]) {
  const pairs = [
    [first, second],
    [second, first],
  ];

  for (const [fns, labels] of pairs) {
    const aggs = fns.map(aggregatorFrom);
    if (aggs.every(Boolean) && !labels.every((x) => aggregatorFrom(x))) {
      return aggs.map((agg, i) => ({
        ...agg,
        name: isBlank(labels[i]) ? agg.name : String(labels[i]),
      }));
    }
  }
  return null;
}

/**
 * Parse the `function` argument into { aggs: [{ name, call }], byRows }. A
 * row of functions gives columns of results, a column of them rows.
 */
function aggregators(fnArg) {
  throwIfError(fnArg);
  if (!Array.isArray(fnArg)) {
    const agg = aggregatorFrom(fnArg);
    if (!agg) fail(ERROR_VALUE);
    return { aggs: [agg], byRows: false };
  }
  const g = grid(fnArg);
  const turned = g[0].map((_, j) => g.map((row) => row[j]));
  const pairs =
    (g.length === 2 && labelled(g)) ||
    (turned.length === 2 && labelled(turned));
  if (pairs) {
    return { aggs: pairs, byRows: g.length !== 2 || !labelled(g) };
  }
  const aggs = g.flat().map(aggregatorFrom);
  if (!aggs.length || !aggs.every(Boolean)) fail(ERROR_VALUE);
  return { aggs, byRows: g.length > 1 && turned.length === 1 };
}

/** `all` returns the values the group is relative to. */
function runAggregate(agg, subset, all) {
  try {
    return toElement(agg.call(subset, agg.twoArgs ? all() : undefined));
  } catch (ex) {
    return toErrorValue(ex);
  }
}

/* -------------------------------------------------------------------------- */
/* Inputs                                                                     */
/* -------------------------------------------------------------------------- */

function mode(value, def, allowed) {
  if (isBlank(value)) return def;
  const n = Math.trunc(toNumber(throwIfError(value)));
  if (allowed && !allowed.includes(n)) fail(ERROR_VALUE);
  return n;
}

function hasAutoHeaders(values) {
  if (values.length < 2) return false;
  const first = values[0][0];
  const second = values[1][0];
  return typeof first === "string" && typeof second === "number";
}

function checkRows(arrays) {
  const rows = arrays[0].length;
  arrays.forEach((a) => {
    if (a.length !== rows) fail(ERROR_VALUE);
  });
  return rows;
}

function filterMask(filterArg, rows, hasHeaders) {
  if (isBlank(filterArg)) return null;
  const g = grid(filterArg);
  const flat = [];
  g.forEach((row) => row.forEach((x) => flat.push(x)));
  let items = flat;
  if (hasHeaders && items.length === rows + 1) items = items.slice(1);
  if (items.length !== rows) fail(ERROR_VALUE);
  return items.map((x) => (isBlank(x) ? false : toBoolean(throwIfError(x))));
}

function headerText(v) {
  if (isBlank(v)) return "";
  return v;
}

/**
 * Split headers from data according to field_headers.
 * Returns { rowsData: [grids], headers: [header rows], show, dataRows }.
 */
function prepare(gridsByKind, fieldHeaders, several) {
  const valuesGrid = gridsByKind.values;
  let fh;
  if (isBlank(fieldHeaders)) fh = hasAutoHeaders(valuesGrid) ? 1 : 0;
  else fh = mode(fieldHeaders, 0, [0, 1, 2, 3]);
  const hasHeaders = fh === 1 || fh === 3;
  // several functions show the headers unless told not to
  const show = fh > 1 || (fh === 1 && several && isBlank(fieldHeaders));
  const out = { hasHeaders, show, generate: fh === 2 };
  Object.keys(gridsByKind).forEach((kind) => {
    const g = gridsByKind[kind];
    out[`${kind}Header`] = hasHeaders ? g[0].map(headerText) : null;
    out[kind] = hasHeaders ? g.slice(1) : g;
  });
  return out;
}

/* -------------------------------------------------------------------------- */
/* Grouping trees                                                             */
/* -------------------------------------------------------------------------- */

function groupKey(v) {
  if (isBlank(v) || v === "") return "b:";
  if (v instanceof Error) return `e:${v.message}`;
  if (typeof v === "string") {
    if (isErrorString(v)) return `e:${toErrorValue(v).message}`;
    return `s:${v.toLowerCase()}`;
  }
  if (typeof v === "number") return `n:${v}`;
  if (typeof v === "boolean") return `l:${v}`;
  return `o:${String(v)}`;
}

function compareKeys(a, b) {
  const aBlank = isBlank(a) || a === "";
  const bBlank = isBlank(b) || b === "";
  if (aBlank && bBlank) return 0;
  if (aBlank || bBlank) return aBlank ? 1 : -1;
  const aErr = a instanceof Error;
  const bErr = b instanceof Error;
  if (aErr || bErr) {
    if (!aErr || !bErr) return aErr ? 1 : -1;
    if (a.message === b.message) return 0;
    return a.message < b.message ? -1 : 1;
  }
  try {
    return compare(a, b);
  } catch (ex) {
    return 0;
  }
}

/**
 * Build a grouping tree over `records` (indices) keyed by the columns of
 * `fields` (rows x levels). Table mode groups by the whole tuple (one level).
 */
function buildTree(fields, records, table) {
  const levels = fields.length ? fields[0].length : 0;
  const root = {
    level: 0,
    path: [],
    indices: records.slice(),
    children: [],
    parent: null,
  };
  if (table) {
    const map = new Map();
    records.forEach((r) => {
      const tuple = fields[r];
      const key = tuple.map(groupKey).join("\u0000");
      let node = map.get(key);
      if (!node) {
        node = {
          level: levels,
          path: tuple.slice(),
          indices: [],
          children: [],
          parent: root,
          tuple: true,
        };
        map.set(key, node);
        root.children.push(node);
      }
      node.indices.push(r);
    });
    return { root, levels };
  }
  const maps = new Map([[root, new Map()]]);
  records.forEach((r) => {
    let node = root;
    for (let level = 1; level <= levels; level++) {
      const value = fields[r][level - 1];
      const key = groupKey(value);
      const childMap = maps.get(node);
      let child = childMap.get(key);
      if (!child) {
        child = {
          level,
          path: node.path.concat([value]),
          indices: [],
          children: [],
          parent: node,
        };
        childMap.set(key, child);
        maps.set(child, new Map());
        node.children.push(child);
      }
      child.indices.push(r);
      node = child;
    }
  });
  return { root, levels };
}

function sortSpecs(sortArg) {
  if (isBlank(sortArg)) return [];
  const g = grid(sortArg);
  const specs = [];
  g.forEach((row) =>
    row.forEach((x) => {
      if (isBlank(x)) return;
      const n = Math.trunc(toNumber(throwIfError(x)));
      if (n === 0) fail(ERROR_VALUE);
      specs.push(n);
    })
  );
  return specs;
}

/**
 * Sort a tree in place. `levels` row-field columns; spec |n| <= levels sorts
 * by a field, larger numbers by `valueOf(node, n - levels - 1)`.
 */
function sortTree(tree, specs, valueCount, valueOf) {
  const { levels } = tree;
  specs.forEach((n) => {
    if (Math.abs(n) > levels + valueCount) fail(ERROR_VALUE);
  });
  const sortChildren = (node) => {
    if (!node.children.length) return;
    const cache = new Map();
    const cached = (child, index) => {
      const key = `${index}`;
      let perNode = cache.get(child);
      if (!perNode) {
        perNode = new Map();
        cache.set(child, perNode);
      }
      if (!perNode.has(key)) perNode.set(key, valueOf(child, index));
      return perNode.get(key);
    };
    const tupleMode = node.children[0].tuple;
    node.children.sort((a, b) => {
      for (let i = 0; i < specs.length; i++) {
        const n = specs[i];
        const col = Math.abs(n);
        const dir = n < 0 ? -1 : 1;
        let c = 0;
        if (col <= levels) {
          if (tupleMode) c = compareKeys(a.path[col - 1], b.path[col - 1]);
          else if (col === a.level)
            c = compareKeys(a.path[col - 1], b.path[col - 1]);
          else continue;
        } else {
          c = compareKeys(
            cached(a, col - levels - 1),
            cached(b, col - levels - 1)
          );
        }
        if (c !== 0) return c * dir;
      }
      if (tupleMode) {
        for (let i = 0; i < a.path.length; i++) {
          const c = compareKeys(a.path[i], b.path[i]);
          if (c !== 0) return c;
        }
        return 0;
      }
      return compareKeys(a.path[a.level - 1], b.path[b.level - 1]);
    });
    node.children.forEach(sortChildren);
  };
  sortChildren(tree.root);
}

/**
 * Flatten a tree into display entries: { kind: "leaf"|"sub"|"total", node }.
 */
function flattenTree(tree, depth, table) {
  const out = [];
  const absDepth = Math.abs(depth);

  if (tree.levels === 0) {
    return [{ kind: "leaf", node: tree.root }];
  }
  // a total for every level needs that many fields
  if (absDepth > tree.levels) {
    fail(ERROR_VALUE);
  }
  const top = depth < 0;
  const subtotalLevels = table ? 0 : Math.max(0, absDepth - 1);
  const walk = (node) => {
    node.children.forEach((child) => {
      if (child.level >= tree.levels || child.tuple) {
        out.push({ kind: "leaf", node: child });
        return;
      }
      const sub = child.level <= subtotalLevels;
      if (sub && top) out.push({ kind: "sub", node: child });
      walk(child);
      if (sub && !top) out.push({ kind: "sub", node: child });
    });
  };
  if (absDepth >= 1 && top) out.push({ kind: "total", node: tree.root });
  walk(tree.root);
  if (absDepth >= 1 && !top) out.push({ kind: "total", node: tree.root });
  return out;
}

function labelCells(entry, levels, subtotals) {
  const cells = new Array(levels).fill("");
  if (entry.kind === "total") {
    if (levels) cells[0] = subtotals ? "Grand Total" : "Total";
    return cells;
  }
  const path = entry.node.path;
  for (let i = 0; i < path.length && i < levels; i++) {
    const v = path[i];
    cells[i] = isBlank(v) ? "" : v;
  }
  return cells;
}

function column(values, indices, j) {
  return indices.map((r) => [values[r][j]]);
}

function generatedNames(prefix, count) {
  return Array.from({ length: count }, (_, i) => `${prefix} ${i + 1}`);
}

/** The cells of a header row above the labels of the rows. */
function leftHeader(names, count) {
  return Array.from({ length: count }, (_, i) => (names && names[i]) || "");
}

/** Value-column descriptors in function-major order. */
function valueColumns(aggs, valueCount) {
  const cols = [];
  aggs.forEach((agg, f) => {
    for (let v = 0; v < valueCount; v++) cols.push({ agg, f, v });
  });
  return cols;
}

function valueHeaderRows(cols, named, valueNames) {
  const rows = [];
  if (named) rows.push(cols.map((c) => c.agg.name));
  if (valueNames) rows.push(cols.map((c) => valueNames[c.v]));
  return rows;
}

/* -------------------------------------------------------------------------- */
/* GROUPBY                                                                    */
/* -------------------------------------------------------------------------- */

function GROUPBY(
  rowFields,
  values,
  fn,
  fieldHeaders,
  totalDepth,
  sortOrder,
  filterArray,
  fieldRelationship
) {
  if (fn === undefined) fail(ERROR_VALUE);
  const { aggs, byRows } = aggregators(fn);
  const input = prepare(
    { rows: grid(rowFields), values: grid(values) },
    fieldHeaders,
    aggs.length > 1
  );
  const dataRows = checkRows([input.rows, input.values]);
  const levels = input.rows.length
    ? input.rows[0].length
    : grid(rowFields)[0].length;
  const valueCount = input.values.length
    ? input.values[0].length
    : grid(values)[0].length;
  const relationship = mode(fieldRelationship, 0, [0, 1]);
  const table = relationship === 1 && levels > 1;
  const depth = mode(totalDepth, 1);
  const mask = filterMask(filterArray, dataRows, input.hasHeaders);
  const records = [];
  for (let r = 0; r < dataRows; r++) if (!mask || mask[r]) records.push(r);
  if (!records.length) fail(ERROR_CALC);

  // the functions beside each other, or below each other in every group
  const cols = valueColumns(byRows ? aggs.slice(0, 1) : aggs, valueCount);
  const lines = byRows ? aggs : [null];
  const labelCount = levels + (byRows ? 1 : 0);
  const allColumns = [];
  const allColumn = (v) => {
    if (!allColumns[v]) allColumns[v] = column(input.values, records, v);
    return allColumns[v];
  };
  const cellFor = (node, c) =>
    runAggregate(c.agg, column(input.values, node.indices, c.v), () =>
      allColumn(c.v)
    );

  const tree = buildTree(input.rows, records, table);
  sortTree(tree, sortSpecs(sortOrder), cols.length, (node, i) =>
    cellFor(node, cols[i])
  );
  const entries = flattenTree(tree, depth, table);
  const subtotals = Math.abs(depth) > 1 && !table;

  let rowNames = null;
  let valueNames = null;
  if (input.show) {
    rowNames = input.generate
      ? generatedNames("Row Field", levels)
      : input.rowsHeader;
    valueNames = input.generate
      ? generatedNames("Value", valueCount)
      : input.valuesHeader;
  }
  const out = [];
  const headerRows = valueHeaderRows(
    cols,
    aggs.length > 1 && !byRows,
    valueNames
  );
  headerRows.forEach((row, i) => {
    const last = i === headerRows.length - 1;
    out.push(leftHeader(last && rowNames, labelCount).concat(row));
  });
  entries.forEach((entry) => {
    lines.forEach((agg) => {
      out.push(
        labelCells(entry, levels, subtotals).concat(
          agg ? [agg.name] : [],
          cols.map((c) => cellFor(entry.node, agg ? { ...c, agg } : c))
        )
      );
    });
  });
  return out;
}

/* -------------------------------------------------------------------------- */
/* PIVOTBY                                                                    */
/* -------------------------------------------------------------------------- */

// The largest array a formula computes here, as in ./lookup-array.js.
const MAX_CELLS = 10000000;

const recordSets = new WeakMap();

function recordSet(node) {
  let set = recordSets.get(node);
  if (!set) {
    set = new Set(node.indices);
    recordSets.set(node, set);
  }
  return set;
}

/** Records two groups share, in order; costs the size of the smaller one. */
function intersect(a, b) {
  const [few, many] = a.indices.length < b.indices.length ? [a, b] : [b, a];
  const set = recordSet(many);
  return few.indices.filter((r) => set.has(r));
}

/** The fields of PIVOTBY; without any (left out) there is one group. */
function pivotFields(fields, rows) {
  return fields === undefined ? rows.map(() => []) : grid(fields);
}

function PIVOTBY(
  rowFields,
  colFields,
  values,
  fn,
  fieldHeaders,
  rowTotalDepth,
  rowSortOrder,
  colTotalDepth,
  colSortOrder,
  filterArray,
  relativeTo
) {
  if (fn === undefined) fail(ERROR_VALUE);
  const { aggs, byRows } = aggregators(fn);
  const valueGrid = grid(values);
  const rowGrid = pivotFields(rowFields, valueGrid);
  const colGrid = pivotFields(colFields, valueGrid);
  const input = prepare(
    { rows: rowGrid, cols: colGrid, values: valueGrid },
    fieldHeaders,
    aggs.length > 1
  );
  const dataRows = checkRows([input.rows, input.cols, input.values]);
  const rowLevels = rowGrid[0].length;
  const colLevels = colGrid[0].length;
  const valueCount = valueGrid[0].length;
  const relative = mode(relativeTo, 0, [0, 1, 2, 3, 4]);
  const mask = filterMask(filterArray, dataRows, input.hasHeaders);
  const records = [];
  for (let r = 0; r < dataRows; r++) if (!mask || mask[r]) records.push(r);
  if (!records.length) fail(ERROR_CALC);

  // the functions beside each other, or below each other in every group
  const cols = valueColumns(byRows ? aggs.slice(0, 1) : aggs, valueCount);
  const lines = byRows ? aggs : [null];
  const labelCount = rowLevels + (byRows ? 1 : 0);
  const rowTree = buildTree(input.rows, records, false);
  const colTree = buildTree(input.cols, records, false);
  const contextOf = (rowNode, colNode) => {
    switch (relative) {
      case 1:
        return rowNode.indices;
      case 2:
        return records;
      case 3:
        return (colNode.parent || colNode).indices;
      case 4:
        return intersect(rowNode.parent || rowNode, colNode);
      default:
        return colNode.indices;
    }
  };
  const contextColumns = new Map();
  const contextColumn = (rowNode, colNode, v) => {
    const indices = contextOf(rowNode, colNode);
    let byValue = contextColumns.get(indices);
    if (!byValue) {
      byValue = [];
      // Relative to the parent row, the records are those of a single cell.
      if (relative !== 4) contextColumns.set(indices, byValue);
    }
    if (!byValue[v]) byValue[v] = column(input.values, indices, v);
    return byValue[v];
  };
  const cellFor = (rowNode, colNode, c) => {
    const indices = intersect(rowNode, colNode);
    if (!indices.length) return "";
    return runAggregate(c.agg, column(input.values, indices, c.v), () =>
      contextColumn(rowNode, colNode, c.v)
    );
  };
  sortTree(rowTree, sortSpecs(rowSortOrder), valueCount, (node, i) =>
    cellFor(node, colTree.root, { agg: aggs[0], v: i })
  );
  sortTree(colTree, sortSpecs(colSortOrder), valueCount, (node, i) =>
    cellFor(rowTree.root, node, { agg: aggs[0], v: i })
  );
  const rowDepth = mode(rowTotalDepth, 1);
  const colDepth = mode(colTotalDepth, 1);
  const rowEntries = flattenTree(rowTree, rowDepth, false);
  const colEntries = flattenTree(colTree, colDepth, false);
  if (
    rowEntries.length * colEntries.length * cols.length * lines.length >
    MAX_CELLS
  ) {
    fail(ERROR_NUM);
  }

  let rowNames = null;
  let colNames = null;
  let valueNames = null;
  if (input.show) {
    rowNames = input.generate
      ? generatedNames("Row Field", rowLevels)
      : input.rowsHeader;
    colNames = input.generate
      ? generatedNames("Col Field", colLevels)
      : input.colsHeader;
    valueNames = input.generate
      ? generatedNames("Value", valueCount)
      : input.valuesHeader;
  }

  // Header block: the names of the column fields, one row per column level,
  // then the functions and the names of the values.
  const dataColumns = [];
  colEntries.forEach((entry) => {
    cols.forEach((c) => dataColumns.push({ entry, c }));
  });
  const out = [];
  if (colNames && colLevels) {
    out.push(
      leftHeader(null, labelCount).concat(
        dataColumns.map((_, i) => colNames[i] ?? "")
      )
    );
  }
  for (let level = 0; level < colLevels; level++) {
    out.push(
      leftHeader(null, labelCount).concat(
        dataColumns.map(
          ({ entry }) =>
            labelCells(entry, colLevels, Math.abs(colDepth) > 1)[level]
        )
      )
    );
  }
  const headerRows = valueHeaderRows(
    dataColumns.map(({ c }) => c),
    aggs.length > 1 && !byRows,
    valueNames
  );
  headerRows.forEach((row, i) => {
    const last = i === headerRows.length - 1;
    out.push(leftHeader(last && rowNames, labelCount).concat(row));
  });
  rowEntries.forEach((rowEntry) => {
    lines.forEach((agg) => {
      out.push(
        labelCells(rowEntry, rowLevels, Math.abs(rowDepth) > 1).concat(
          agg ? [agg.name] : [],
          dataColumns.map(({ entry, c }) =>
            cellFor(rowEntry.node, entry.node, agg ? { ...c, agg } : c)
          )
        )
      );
    });
  });
  return out;
}

export default { GROUPBY, PIVOTBY };
