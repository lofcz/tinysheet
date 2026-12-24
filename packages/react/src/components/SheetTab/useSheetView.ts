import { useContext, useEffect, useRef } from "react";
import WorkbookContext from "../../context";
import { restoreSheetView } from "./activate";

/**
 * The view (scroll, selection) of the sheet being shown comes back, however
 * the sheet was switched. Belongs to one component that is always mounted:
 * sheets are also switched while the tabs are hidden (`showSheetTabs`).
 */
export function useSheetView() {
  const { context, setContext } = useContext(WorkbookContext);
  const restoredFor = useRef<string | undefined>(undefined);
  useEffect(() => {
    if (restoredFor.current === context.currentSheetId) return;
    restoredFor.current = context.currentSheetId;
    setContext((draftCtx) => {
      restoreSheetView(draftCtx);
    });
  }, [context.currentSheetId, setContext]);
}
