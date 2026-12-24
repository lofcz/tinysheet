import type { Context } from "@lofcz/tinysheet-core";

type Freeze = NonNullable<
  ReturnType<Context["getRefs"]>["globalCache"]["freezen"]
>[string];

/**
 * How far an overlay of cell (r, c) must move (px): the overlays scroll with
 * the sheet, the cells of the frozen panes do not.
 */
export function frozenOffset(
  ctx: Context,
  freeze: Freeze | undefined,
  r: number,
  c: number
) {
  const rows = freeze?.horizontal?.freezenhorizontaldata;
  const columns = freeze?.vertical?.freezenverticaldata;
  return {
    top: rows && r < rows[1] ? ctx.scrollTop - rows[2] : 0,
    left: columns && c < columns[1] ? ctx.scrollLeft - columns[2] : 0,
  };
}
