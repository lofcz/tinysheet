import type React from "react";

/** Arrow keys, Home and End move the focus between the rows of a list. */
export function moveRowFocus(e: React.KeyboardEvent<HTMLElement>) {
  const row = e.currentTarget;
  const rows = Array.from(
    row.parentElement?.querySelectorAll<HTMLElement>("[tabindex]") ?? []
  );
  const at = rows.indexOf(row);
  const to = {
    ArrowDown: at + 1,
    ArrowUp: at - 1,
    Home: 0,
    End: rows.length - 1,
  }[e.key];
  if (to == null) return false;
  e.preventDefault();
  rows[Math.max(0, Math.min(to, rows.length - 1))]?.focus();
  return true;
}
