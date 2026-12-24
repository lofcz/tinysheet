import {
  cellText,
  clipDuplicatesRange,
  dataToolsLocale,
  detectHeaderRow,
  formatLocaleText,
  getSortRegion,
  getFlowdata,
  indexToColumnChar,
  locale,
  removeDuplicates,
  RemoveDuplicatesResult,
} from "@lofcz/tinysheet-core";
import React, { useContext, useMemo, useState } from "react";
import WorkbookContext from "../../context";
import { useDialog } from "../../hooks/useDialog";
import { ListChecks } from "lucide-react";
import { Button, DialogShell } from "../ui";
import "../DataVerification/dataTools.css";
import DtCheck from "../DataVerification/DtCheck";

/**
 * Excel's Remove Duplicates: choose the columns to compare, whether the
 * first row is a header, then report what was removed.
 */
const RemoveDuplicates: React.FC = () => {
  const { context, setContext } = useContext(WorkbookContext);
  const { showDialog, hideDialog } = useDialog();
  const t = dataToolsLocale(context).removeDuplicates;
  const { sort: sortLocale, drag } = locale(context);
  const data = getFlowdata(context);

  const range = useMemo(() => {
    const sel = context.luckysheet_select_save?.[0];
    if (!sel || !data) return null;
    if (sel.row[0] === sel.row[1] && sel.column[0] === sel.column[1]) {
      return getSortRegion(data, sel.row[0], sel.column[0]);
    }
    return clipDuplicatesRange(data, sel);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  const [hasHeaders, setHasHeaders] = useState(() =>
    range && data ? detectHeaderRow(data, range) : false
  );
  const allColumns = useMemo(() => {
    if (!range) return [];
    const out: number[] = [];
    for (let c = range.column[0]; c <= range.column[1]; c += 1) out.push(c);
    return out;
  }, [range]);
  const [checked, setChecked] = useState<number[]>(allColumns);
  const [error, setError] = useState("");

  if (!range || !data) return null;
  if ((context.luckysheet_select_save?.length ?? 0) > 1) {
    return (
      <DialogShell
        title={t.title}
        onClose={hideDialog}
        footer={
          <Button variant="primary" onClick={hideDialog}>
            {t.ok}
          </Button>
        }
      >
        {drag.noMulti}
      </DialogShell>
    );
  }

  const label = (c: number) => {
    const name = `${dataToolsLocale(context).sort.column} ${indexToColumnChar(
      c
    )}`;
    if (!hasHeaders) return name;
    return cellText(data[range.row[0]]?.[c]) || name;
  };

  const onOk = () => {
    if (checked.length === 0) {
      setError(t.noColumns);
      return;
    }
    for (let r = range.row[0]; r <= range.row[1]; r += 1) {
      for (let c = range.column[0]; c <= range.column[1]; c += 1) {
        if (data[r]?.[c]?.mc != null) {
          setError(sortLocale.mergeError);
          return;
        }
      }
    }
    const options = {
      range,
      columns: checked,
      hasHeader: hasHeaders,
    };
    let result: RemoveDuplicatesResult | undefined;
    setContext((ctx) => {
      result = removeDuplicates(ctx, options);
      if (result.removed === 0) return;
      ctx.luckysheet_select_save = [
        {
          row: range.row,
          column: range.column,
          row_focus: range.row[0],
          column_focus: range.column[0],
        },
      ];
    });
    hideDialog();
    // (React has run the update by then)
    window.setTimeout(() => {
      // refused: the protection has its own message
      if (!result || result.unique === 0) return;
      const { removed, unique } = result;
      showDialog(
        removed > 0 ? formatLocaleText(t.result, { removed, unique }) : t.none,
        "ok"
      );
    });
  };

  return (
    <DialogShell
      title={t.title}
      className="fortune-dt-dialog fortune-remove-duplicates"
      onClose={hideDialog}
      onConfirm={onOk}
      footer={
        <>
          <Button variant="secondary" onClick={hideDialog}>
            {t.cancel}
          </Button>
          <Button variant="primary" onClick={onOk}>
            {t.ok}
          </Button>
        </>
      }
    >
      <div className="fortune-dt-subtitle">{t.prompt}</div>
      <div className="fortune-dt-row" style={{ marginBottom: 10 }}>
        <Button
          size="sm"
          className="fortune-dt-icon-button"
          icon={ListChecks}
          onClick={() => setChecked(allColumns)}
        >
          {t.selectAll}
        </Button>
        <Button
          size="sm"
          className="fortune-dt-icon-button"
          onClick={() => setChecked([])}
        >
          {t.unselectAll}
        </Button>
        <div style={{ flex: 1 }} />
        <DtCheck
          style={{ margin: 0 }}
          checked={hasHeaders}
          onChange={(v) => setHasHeaders(v)}
        >
          {t.hasHeaders}
        </DtCheck>
      </div>
      <div className="fortune-dt-scroll fortune-rd-columns">
        <div className="fortune-dt-section-title">{t.columns}</div>
        {allColumns.map((c) => (
          <DtCheck
            key={c}
            checked={checked.includes(c)}
            onChange={(v) => {
              setError("");
              setChecked((prev) =>
                v
                  ? [...prev, c].sort((a, b) => a - b)
                  : prev.filter((x) => x !== c)
              );
            }}
          >
            {label(c)}
          </DtCheck>
        ))}
      </div>
      {error && (
        <div className="fortune-dt-error" style={{ marginTop: 8 }}>
          {error}
        </div>
      )}
    </DialogShell>
  );
};

export default RemoveDuplicates;
