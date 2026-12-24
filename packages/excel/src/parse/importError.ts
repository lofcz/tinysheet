/** Why a file could not be imported (`code`), with a readable message. */
export class ExcelImportError extends Error {
  code: "unsupported-format" | "not-a-zip" | "no-workbook" | "too-large";

  constructor(code: ExcelImportError["code"], message: string) {
    super(message);
    this.name = "ExcelImportError";
    this.code = code;
  }
}

/** Whether a reader gave up on the size of a package, not on its form. */
export function isTooLarge(error: unknown) {
  if (error instanceof ExcelImportError) return error.code === "too-large";
  // the engine's own word for a text or a list beyond its limits
  if (error instanceof RangeError && /length|allocation/i.test(error.message))
    return true;
  return /refusing to inflate|too (?:large|many)|workbook has more than \d+/i.test(
    error instanceof Error ? error.message : ""
  );
}
