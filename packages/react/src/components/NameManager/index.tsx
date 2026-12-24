import React, {
  useContext,
  useEffect,
  useId,
  useMemo,
  useRef,
  useState,
} from "react";
import {
  absoluteRangeText,
  createNamesFromSelection,
  deleteDefinedName,
  editGroupedSheets,
  evaluateDefinedName,
  getDefinedNames,
  locale,
  refersToForActiveCell,
  saveDefinedName,
  selectionAsNameRange,
  sheetNameById,
  validateDefinedName,
} from "@lofcz/tinysheet-core";
import type { DefinedNameEntry } from "@lofcz/tinysheet-core";
import WorkbookContext from "../../context";
import { useDialog } from "../../hooks/useDialog";
import { Button, DialogShell } from "../ui";
import { moveRowFocus } from "./listRows";
import "./index.css";

type Mode =
  | { kind: "list" }
  | { kind: "edit"; entry: DefinedNameEntry | null }
  | { kind: "fromSelection" };

type Filter = "all" | "workbook" | "sheet" | "errors";

const ERROR_KEYS: Record<string, string> = {
  empty: "errorEmpty",
  tooLong: "errorTooLong",
  invalidChars: "errorInvalidChars",
  cellReference: "errorCellReference",
  reserved: "errorReserved",
  duplicate: "errorDuplicate",
  emptyDefinition: "errorEmptyDefinition",
};

const TextButton: React.FC<{
  onClick: () => void;
  primary?: boolean;
  disabled?: boolean;
  children: React.ReactNode;
}> = ({ onClick, primary, disabled, children }) => (
  <Button
    variant={primary ? "primary" : "secondary"}
    disabled={disabled}
    onClick={onClick}
  >
    {children}
  </Button>
);

const nameKey = (e: { name: string; scope: string | null }) =>
  `${e.scope ?? ""}|${e.name}`;

/** New / Edit Name form. */
const NameEditor: React.FC<{
  entry: DefinedNameEntry | null;
  /** `saved`: the name as it is now; none when cancelled. */
  onDone: (saved?: { name: string; scope: string | null }) => void;
}> = ({ entry, onDone }) => {
  const { context, setContext } = useContext(WorkbookContext);
  const { definedNames: t, button } = locale(context);
  const defaultRefersTo = useMemo(() => {
    // relative references show as seen from the active cell (Excel), so
    // saving the text unchanged keeps the definition
    if (entry) return refersToForActiveCell(context, entry.refersTo);
    const range = selectionAsNameRange(context);
    if (!range) return "=";
    return `=${absoluteRangeText(
      sheetNameById(context, range.sheetId),
      range.row[0],
      range.column[0],
      range.row[1],
      range.column[1]
    )}`;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [entry]);
  const [name, setName] = useState(entry?.name ?? "");
  const [scope, setScope] = useState<string>(entry?.scope ?? "");
  const [comment, setComment] = useState(entry?.comment ?? "");
  const [refersTo, setRefersTo] = useState(defaultRefersTo);
  const [error, setError] = useState<string | null>(null);
  const uid = useId();
  const nameRef = useRef<HTMLInputElement>(null);
  useEffect(() => nameRef.current?.focus(), []);

  const save = () => {
    if (context.allowEdit === false) return;
    const sc = scope || null;
    const previous = entry
      ? { name: entry.name, scope: entry.scope }
      : undefined;
    const err =
      validateDefinedName(context, name, sc, previous) ??
      (refersTo.trim() && refersTo.trim() !== "=" ? null : "emptyDefinition");
    if (err) {
      // @ts-ignore
      setError(t[ERROR_KEYS[err]] ?? err);
      return;
    }
    setContext((ctx) => {
      // formulas that follow a renamed name are no entries
      editGroupedSheets(ctx);
      saveDefinedName(
        ctx,
        {
          name: name.trim(),
          refersTo,
          scope: sc,
          comment: comment || undefined,
        },
        previous
      );
    });
    onDone({ name: name.trim(), scope: sc });
  };

  return (
    <DialogShell
      title={entry ? t.editNameTitle : t.newNameTitle}
      className="fortune-name-editor"
      onClose={() => onDone()}
      onConfirm={save}
      footer={
        <>
          <TextButton onClick={() => onDone()}>{button.cancel}</TextButton>
          <TextButton primary onClick={save}>
            {button.confirm}
          </TextButton>
        </>
      }
    >
      <div className="fortune-name-editor-row">
        <label htmlFor={`${uid}-name`}>{t.name}</label>
        <input
          id={`${uid}-name`}
          ref={nameRef}
          type="text"
          value={name}
          onChange={(e) => {
            setName(e.target.value);
            setError(null);
          }}
        />
      </div>
      <div className="fortune-name-editor-row">
        <label htmlFor={`${uid}-scope`}>{t.scope}</label>
        <select
          id={`${uid}-scope`}
          value={scope}
          onChange={(e) => setScope(e.target.value)}
        >
          <option value="">{t.scopeWorkbook}</option>
          {context.luckysheetfile.map((s) => (
            <option key={s.id} value={s.id}>
              {s.name}
            </option>
          ))}
        </select>
      </div>
      <div className="fortune-name-editor-row">
        <label htmlFor={`${uid}-comment`}>{t.comment}</label>
        <textarea
          id={`${uid}-comment`}
          rows={3}
          value={comment}
          onChange={(e) => setComment(e.target.value)}
        />
      </div>
      <div className="fortune-name-editor-row">
        <label htmlFor={`${uid}-refers`}>{t.refersTo}</label>
        <input
          id={`${uid}-refers`}
          type="text"
          value={refersTo}
          spellCheck={false}
          onChange={(e) => {
            setRefersTo(e.target.value);
            setError(null);
          }}
        />
      </div>
      {error && (
        <div className="fortune-name-manager-error" role="alert">
          {error}
        </div>
      )}
    </DialogShell>
  );
};

/** "Create Names from Selection" form. */
const CreateFromSelection: React.FC<{ onDone: () => void }> = ({ onDone }) => {
  const { context, setContext } = useContext(WorkbookContext);
  const { definedNames: t, button } = locale(context);
  const [opts, setOpts] = useState({
    top: true,
    left: false,
    bottom: false,
    right: false,
  });
  const range = selectionAsNameRange(context);
  const uid = useId();
  const keys: [keyof typeof opts, string][] = [
    ["top", t.topRow],
    ["left", t.leftColumn],
    ["bottom", t.bottomRow],
    ["right", t.rightColumn],
  ];
  const confirm = () => {
    if (!range || context.allowEdit === false) return;
    setContext((ctx) => {
      createNamesFromSelection(ctx, range, opts);
    });
    onDone();
  };
  return (
    <DialogShell
      title={t.createFromSelectionTitle}
      className="fortune-name-editor fortune-name-from-selection"
      onClose={onDone}
      onConfirm={confirm}
      footer={
        <>
          <TextButton onClick={onDone}>{button.cancel}</TextButton>
          <TextButton primary disabled={!range} onClick={confirm}>
            {button.confirm}
          </TextButton>
        </>
      }
    >
      {keys.map(([key, label]) => (
        <div key={key} className="fortune-name-editor-check">
          <input
            id={`${uid}-${key}`}
            type="checkbox"
            checked={opts[key]}
            onChange={(e) => setOpts({ ...opts, [key]: e.target.checked })}
          />
          <label htmlFor={`${uid}-${key}`}>{label}</label>
        </div>
      ))}
    </DialogShell>
  );
};

/**
 * Excel's Name Manager: list, filter, new, edit, delete. `initialMode`
 * "newName" shows only the New Name form (Define Name), closing the dialog
 * when it is done.
 */
export const NameManager: React.FC<{
  initialMode?: "fromSelection" | "newName";
}> = ({ initialMode }) => {
  const { context, setContext, refs } = useContext(WorkbookContext);
  const { hideDialog } = useDialog();
  const { definedNames: t, button } = locale(context);
  const [mode, setMode] = useState<Mode>(() => {
    if (initialMode === "fromSelection") return { kind: "fromSelection" };
    if (initialMode === "newName") return { kind: "edit", entry: null };
    return { kind: "list" };
  });
  const [filter, setFilter] = useState<Filter>("all");
  const [query, setQuery] = useState("");
  const [selected, setSelected] = useState<string | null>(null);
  const editable = context.allowEdit !== false;
  const rowRef = useRef<HTMLTableRowElement>(null);
  const listRef = useRef<HTMLDivElement>(null);
  /** The list takes the keyboard once it is rendered again. */
  const refocus = useRef(false);
  useEffect(() => {
    if (!refocus.current || mode.kind !== "list") return;
    refocus.current = false;
    (
      rowRef.current ?? listRef.current?.querySelector<HTMLElement>("button")
    )?.focus();
  });
  const showList = () => {
    refocus.current = true;
    setMode({ kind: "list" });
  };

  const rows = useMemo(() => {
    const sheetName = (id: string | null) =>
      id == null ? t.scopeWorkbook : (sheetNameById(context, id) ?? "");
    return getDefinedNames(context)
      .filter((e) => !e.hidden)
      .map((e) => ({
        entry: e,
        key: nameKey(e),
        value: evaluateDefinedName(context, e),
        scopeName: sheetName(e.scope),
      }))
      .sort((a, b) => a.entry.name.localeCompare(b.entry.name));
  }, [context, t.scopeWorkbook]);

  const visible = rows.filter((row) => {
    if (filter === "workbook" && row.entry.scope != null) return false;
    if (filter === "sheet" && row.entry.scope == null) return false;
    if (filter === "errors" && !/^#[A-Z/0-9]+[!?]?$/.test(row.value)) {
      return false;
    }
    if (query && !row.entry.name.toLowerCase().includes(query.toLowerCase())) {
      return false;
    }
    return true;
  });
  const current = visible.find((row) => row.key === selected) ?? null;

  const edit = (entry: DefinedNameEntry | null) => {
    if (editable) setMode({ kind: "edit", entry });
  };
  const remove = () => {
    if (!current || !editable) return;
    const { name, scope } = current.entry;
    setContext((ctx) => {
      deleteDefinedName(ctx, name, scope);
    });
    const at = visible.indexOf(current);
    const next = visible[at + 1] ?? visible[at - 1];
    setSelected(at >= 0 && next ? next.key : null);
    refocus.current = true;
  };

  if (mode.kind === "edit") {
    return (
      <NameEditor
        entry={mode.entry}
        onDone={(saved) => {
          if (saved) setSelected(nameKey(saved));
          if (initialMode === "newName") {
            hideDialog();
            refs.cellInput.current?.focus({ preventScroll: true });
          } else showList();
        }}
      />
    );
  }
  if (mode.kind === "fromSelection") {
    return (
      <CreateFromSelection
        onDone={() => {
          // opened on its own (Formulas › Create from Selection,
          // Ctrl+Shift+F3): OK and Cancel close it, as in Excel
          if (initialMode === "fromSelection") {
            hideDialog();
            refs.cellInput.current?.focus({ preventScroll: true });
          } else showList();
        }}
      />
    );
  }

  return (
    <DialogShell
      title={t.nameManager}
      className="fortune-name-manager"
      onClose={hideDialog}
      footerStart={
        <TextButton
          disabled={!editable}
          onClick={() => setMode({ kind: "fromSelection" })}
        >
          {t.createFromSelection}
        </TextButton>
      }
      footer={<TextButton onClick={hideDialog}>{button.close}</TextButton>}
    >
      <div ref={listRef} className="fortune-name-manager-toolbar">
        <TextButton disabled={!editable} onClick={() => edit(null)}>
          {t.newName}
        </TextButton>
        <TextButton
          disabled={!current || !editable}
          onClick={() => current && edit(current.entry)}
        >
          {t.editName}
        </TextButton>
        <TextButton disabled={!current || !editable} onClick={remove}>
          {t.deleteName}
        </TextButton>
        <div className="fortune-name-manager-spacer" />
        <select
          aria-label={t.filterAll}
          value={filter}
          onChange={(e) => setFilter(e.target.value as Filter)}
        >
          <option value="all">{t.filterAll}</option>
          <option value="workbook">{t.filterWorkbook}</option>
          <option value="sheet">{t.filterSheet}</option>
          <option value="errors">{t.filterErrors}</option>
        </select>
        <input
          type="text"
          placeholder={t.filterPlaceholder}
          aria-label={t.filterPlaceholder}
          value={query}
          onChange={(e) => setQuery(e.target.value)}
        />
      </div>
      <div className="fortune-name-manager-table-wrap">
        <table className="fortune-name-manager-table">
          <thead>
            <tr>
              <th>{t.columnName}</th>
              <th>{t.columnValue}</th>
              <th>{t.columnRefersTo}</th>
              <th>{t.columnScope}</th>
              <th>{t.columnComment}</th>
            </tr>
          </thead>
          <tbody>
            {visible.map((row, i) => (
              <tr
                key={row.key}
                ref={row.key === selected ? rowRef : undefined}
                aria-selected={row.key === selected}
                tabIndex={
                  row.key === selected ||
                  (i === 0 && !visible.some((x) => x.key === selected))
                    ? 0
                    : -1
                }
                onClick={() => setSelected(row.key)}
                onFocus={() => setSelected(row.key)}
                onDoubleClick={() => edit(row.entry)}
                onKeyDown={(e) => {
                  if (moveRowFocus(e)) return;
                  if (e.key === "Enter") {
                    e.preventDefault();
                    edit(row.entry);
                  } else if (e.key === "Delete") {
                    e.preventDefault();
                    remove();
                  }
                }}
              >
                <td>{row.entry.name}</td>
                <td>{row.value}</td>
                <td>{refersToForActiveCell(context, row.entry.refersTo)}</td>
                <td>{row.scopeName}</td>
                <td>{row.entry.comment ?? ""}</td>
              </tr>
            ))}
          </tbody>
        </table>
        {visible.length === 0 && (
          <div className="fortune-name-manager-empty">
            {rows.length === 0 ? t.empty : t.noMatch}
          </div>
        )}
      </div>
      <div className="fortune-name-manager-refers">
        <span>{t.refersTo}</span>
        <input
          type="text"
          readOnly
          value={
            current
              ? refersToForActiveCell(context, current.entry.refersTo)
              : ""
          }
        />
      </div>
    </DialogShell>
  );
};

export default NameManager;
