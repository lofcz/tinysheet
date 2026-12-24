import { useContext, useState } from "react";
import WorkbookContext from "../../context";

/**
 * Whether the sheet a dialog was opened on is still the one shown. Another
 * editor or the host can show another one meanwhile (or delete it), whose
 * cells the dialog must not change.
 */
export function useOpenedSheetShown() {
  const { context } = useContext(WorkbookContext);
  const [sheetId] = useState(context.currentSheetId);
  return context.currentSheetId === sheetId;
}
