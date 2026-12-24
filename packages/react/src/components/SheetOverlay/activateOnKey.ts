import type React from "react";

/** Enter and Space press a focused control that is no <button>. */
export function activateOnKey(action: () => void) {
  return (e: React.KeyboardEvent) => {
    if (e.key !== "Enter" && e.key !== " ") return;
    e.preventDefault();
    e.stopPropagation();
    action();
  };
}
