const collators: Record<string, Intl.Collator> = {};

function collator(caseSensitive: boolean) {
  const key = caseSensitive ? "cs" : "ci";
  collators[key] ??= new Intl.Collator(undefined, {
    sensitivity: caseSensitive ? "variant" : "accent",
    caseFirst: "lower",
  });
  return collators[key];
}

/** Compares two texts like a sort does: by language, ignoring case. */
export function compareTexts(a: string, b: string, caseSensitive = false) {
  return collator(caseSensitive).compare(a, b);
}
