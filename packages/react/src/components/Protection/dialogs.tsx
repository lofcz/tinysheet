import {
  AllowEditRange,
  Context,
  ProtectionPasswordHash,
  SHEET_PROTECTION_ACTIONS,
  SheetProtectionAction,
  defaultProtectionActions,
  getSheetProtectionSettings,
  hashProtectionPassword,
  hasProtectionPassword,
  isProtectionActionAllowed,
  isSheetProtected,
  parseSqref,
  protectSheet,
  protectWorkbook,
  protectionLocale,
  protectionRangesToSqref,
  setAllowEditRanges,
} from "@lofcz/tinysheet-core";
import _ from "lodash";
import React, { useContext, useEffect, useRef, useState } from "react";
import WorkbookContext from "../../context";
import { useDialog } from "../../hooks/useDialog";
import "../DataVerification/dataTools.css";
import DtCheck from "../DataVerification/DtCheck";
import { namesOtherSheet } from "../CellTools/otherSheet";
import { moveRowFocus } from "../NameManager/listRows";
import "./index.css";
import { Button, DialogShell } from "../ui";

/** Protect / unprotect cannot be undone (Excel clears the undo list). */
export function useClearUndo() {
  const { refs } = useContext(WorkbookContext);
  return () => {
    // after the pending setContext has been applied
    setTimeout(() => {
      refs.globalCache.undoList = [];
      refs.globalCache.redoList = [];
    });
  };
}

/** A labelled input row. */
const Field: React.FC<{
  label: string;
  children: (id: string) => React.ReactNode;
}> = ({ label, children }) => {
  const id = React.useId();
  return (
    <div className="fortune-dt-field">
      <label className="fortune-dt-label" htmlFor={id}>
        {label}
      </label>
      {children(id)}
    </div>
  );
};

/** Footer of the protection dialogs: [extra] … Cancel, OK. */
const Buttons: React.FC<{
  onOk: () => void;
  onCancel: () => void;
  okText: string;
  cancelText: string;
  busy?: boolean;
  extra?: React.ReactNode;
}> = ({ onOk, onCancel, okText, cancelText, busy, extra }) => (
  <>
    {extra != null && <div className="ts-dialog-footer-start">{extra}</div>}
    <Button variant="secondary" onClick={onCancel}>
      {cancelText}
    </Button>
    <Button
      variant="primary"
      aria-disabled={busy}
      data-testid="protection-ok"
      onClick={() => {
        if (!busy) onOk();
      }}
    >
      {okText}
    </Button>
  </>
);

/** Whether the component is still shown, for what an `await` returns to. */
function useMounted() {
  const mounted = useRef(true);
  useEffect(() => {
    mounted.current = true;
    return () => {
      mounted.current = false;
    };
  }, []);
  return mounted;
}

/**
 * A password prompt (Unprotect Sheet / Workbook, Unlock Range):
 * `check` resolves true when the password is right; unless the user has
 * cancelled meanwhile, `onSuccess` runs then and the dialog closes.
 */
export const PasswordPrompt: React.FC<{
  title: string;
  prompt: string;
  check: (password: string) => Promise<boolean>;
  onSuccess?: () => void;
  onCancel?: () => void;
}> = ({ title, prompt, check, onSuccess, onCancel }) => {
  const { context } = useContext(WorkbookContext);
  const { hideDialog } = useDialog();
  const t = protectionLocale(context);
  const [password, setPassword] = useState("");
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);
  const mounted = useMounted();
  const inputRef = useRef<HTMLInputElement>(null);
  useEffect(() => inputRef.current?.focus(), []);

  const submit = async () => {
    if (busy) return;
    setBusy(true);
    setError("");
    const ok = await check(password);
    if (!mounted.current) return;
    setBusy(false);
    if (ok) {
      hideDialog();
      onSuccess?.();
    } else {
      setError(t.wrongPassword);
      inputRef.current?.select();
    }
  };
  const cancel = () => {
    onCancel?.();
    hideDialog();
  };

  return (
    <DialogShell
      title={title}
      className="fortune-dt-dialog fortune-protection-dialog"
      onClose={cancel}
      footer={
        <Buttons
          onOk={submit}
          onCancel={cancel}
          okText={t.ok}
          cancelText={t.cancel}
          busy={busy}
        />
      }
    >
      <Field label={prompt}>
        {(id) => (
          <input
            id={id}
            ref={inputRef}
            className="fortune-dt-input"
            type="password"
            autoComplete="off"
            value={password}
            data-testid="protection-password"
            onChange={(e) => setPassword(e.target.value)}
          />
        )}
      </Field>
      {busy && <div className="fortune-dt-hint">{t.verifying}</div>}
      {error && (
        <div className="fortune-dt-error" role="alert">
          {error}
        </div>
      )}
    </DialogShell>
  );
};

/** Excel's "Confirm Password" step, then `done` with the hash. */
const ConfirmPassword: React.FC<{
  password: string;
  onDone: (hash: ProtectionPasswordHash) => void;
  onBack: () => void;
}> = ({ password, onDone, onBack }) => {
  const { context } = useContext(WorkbookContext);
  const t = protectionLocale(context);
  const [again, setAgain] = useState("");
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);
  const mounted = useMounted();
  const inputRef = useRef<HTMLInputElement>(null);
  useEffect(() => inputRef.current?.focus(), []);
  const submit = async () => {
    if (busy) return;
    if (again !== password) {
      setError(t.passwordMismatch);
      return;
    }
    setBusy(true);
    const hash = await hashProtectionPassword(password);
    if (!mounted.current) return;
    setBusy(false);
    onDone(hash);
  };
  return (
    <DialogShell
      title={t.confirmPasswordTitle}
      className="fortune-dt-dialog fortune-protection-dialog"
      onClose={onBack}
      footer={
        <Buttons
          onOk={submit}
          onCancel={onBack}
          okText={t.ok}
          cancelText={t.cancel}
          busy={busy}
        />
      }
    >
      <Field label={t.reenterPassword}>
        {(id) => (
          <input
            id={id}
            ref={inputRef}
            className="fortune-dt-input"
            type="password"
            autoComplete="off"
            value={again}
            data-testid="protection-password-confirm"
            onChange={(e) => {
              setAgain(e.target.value);
              setError("");
            }}
          />
        )}
      </Field>
      <div className="fortune-dt-hint fortune-protection-caution">
        {t.passwordCaution}
      </div>
      {busy && <div className="fortune-dt-hint">{t.verifying}</div>}
      {error && (
        <div className="fortune-dt-error" role="alert">
          {error}
        </div>
      )}
    </DialogShell>
  );
};

const HASH_FIELDS = [
  "algorithmName",
  "hashValue",
  "saltValue",
  "spinCount",
  "legacyHash",
  "password",
] as const;

/** Luckysheet data may hold passwords as plain text; they are saved hashed. */
const isPlainPassword = (item: AllowEditRange) =>
  !!item.password && !item.hashValue && !item.legacyHash;

async function hashPlainPassword(item: AllowEditRange) {
  if (!isPlainPassword(item)) return item;
  const hash = await hashProtectionPassword(item.password!);
  return { ..._.omit(item, HASH_FIELDS), ...hash } as AllowEditRange;
}

/** Review › Protect Sheet. */
export const ProtectSheetDialog: React.FC = () => {
  const { context, setContext } = useContext(WorkbookContext);
  const { hideDialog } = useDialog();
  const clearUndo = useClearUndo();
  const t = protectionLocale(context);
  const [sheetId] = useState(context.currentSheetId);
  const [protect, setProtect] = useState(true);
  const [password, setPassword] = useState("");
  const [confirming, setConfirming] = useState(false);
  const [allow, setAllow] = useState<Record<SheetProtectionAction, boolean>>(
    () => {
      const prev = getSheetProtectionSettings(context, sheetId);
      const defaults = defaultProtectionActions();
      const out = {} as Record<SheetProtectionAction, boolean>;
      SHEET_PROTECTION_ACTIONS.forEach((a) => {
        out[a] = prev ? isProtectionActionAllowed(prev, a) : !!defaults[a];
      });
      return out;
    }
  );
  const inputRef = useRef<HTMLInputElement>(null);
  // (also when Confirm Password goes back)
  useEffect(() => inputRef.current?.focus(), [confirming]);

  const apply = (hash: ProtectionPasswordHash) => {
    setContext((ctx: Context) => {
      protectSheet(ctx, sheetId, { allow, password: hash });
    });
    clearUndo();
    hideDialog();
  };

  if (confirming) {
    return (
      <ConfirmPassword
        password={password}
        onDone={apply}
        onBack={() => setConfirming(false)}
      />
    );
  }

  const ok = () => {
    if (!protect) {
      hideDialog();
      return;
    }
    if (password) setConfirming(true);
    else apply({});
  };

  return (
    <DialogShell
      title={t.protectSheetTitle}
      className="fortune-dt-dialog fortune-protection-dialog"
      onClose={hideDialog}
      data-testid="protect-sheet-dialog"
      footer={
        <Buttons
          onOk={ok}
          onCancel={hideDialog}
          okText={t.ok}
          cancelText={t.cancel}
        />
      }
    >
      <DtCheck checked={protect} onChange={setProtect}>
        {t.protectSheetCheckbox}
      </DtCheck>
      <Field label={t.sheetPassword}>
        {(id) => (
          <input
            id={id}
            ref={inputRef}
            className="fortune-dt-input"
            type="password"
            autoComplete="off"
            value={password}
            disabled={!protect}
            data-testid="protection-password"
            onChange={(e) => setPassword(e.target.value)}
          />
        )}
      </Field>
      <div className="fortune-dt-label">{t.allowAllUsers}</div>
      <div className="fortune-dt-scroll fortune-protection-actions">
        {SHEET_PROTECTION_ACTIONS.map((a) => (
          <DtCheck
            key={a}
            checked={allow[a]}
            disabled={!protect}
            onChange={(v) => setAllow((prev) => ({ ...prev, [a]: v }))}
          >
            {t.actions[a]}
          </DtCheck>
        ))}
      </div>
    </DialogShell>
  );
};

/** Review › Protect Workbook (structure). */
export const ProtectWorkbookDialog: React.FC = () => {
  const { context, setContext } = useContext(WorkbookContext);
  const { hideDialog } = useDialog();
  const clearUndo = useClearUndo();
  const t = protectionLocale(context);
  const [structure, setStructure] = useState(true);
  const [password, setPassword] = useState("");
  const [confirming, setConfirming] = useState(false);
  const inputRef = useRef<HTMLInputElement>(null);
  // (also when Confirm Password goes back)
  useEffect(() => inputRef.current?.focus(), [confirming]);

  const apply = (hash: ProtectionPasswordHash) => {
    setContext((ctx: Context) => {
      protectWorkbook(ctx, hash);
    });
    clearUndo();
    hideDialog();
  };

  if (confirming) {
    return (
      <ConfirmPassword
        password={password}
        onDone={apply}
        onBack={() => setConfirming(false)}
      />
    );
  }

  const ok = () => {
    if (!structure) {
      hideDialog();
      return;
    }
    if (password) setConfirming(true);
    else apply({});
  };

  return (
    <DialogShell
      title={t.protectWorkbookTitle}
      className="fortune-dt-dialog fortune-protection-dialog"
      onClose={hideDialog}
      data-testid="protect-workbook-dialog"
      footer={
        <Buttons
          onOk={ok}
          onCancel={hideDialog}
          okText={t.ok}
          cancelText={t.cancel}
        />
      }
    >
      <Field label={t.passwordOptional}>
        {(id) => (
          <input
            id={id}
            ref={inputRef}
            className="fortune-dt-input"
            type="password"
            autoComplete="off"
            value={password}
            data-testid="protection-password"
            onChange={(e) => setPassword(e.target.value)}
          />
        )}
      </Field>
      <div className="fortune-dt-label">{t.protectWorkbookFor}</div>
      <div className="fortune-dt-section">
        <DtCheck checked={structure} onChange={setStructure}>
          {t.structure}
        </DtCheck>
      </div>
    </DialogShell>
  );
};

type EditState = {
  index: number | null;
  name: string;
  sqref: string;
  password: string;
  error: string;
};

/** Review › Allow Edit Ranges. */
export const AllowEditRangesDialog: React.FC<{
  onProtectSheet?: () => void;
}> = ({ onProtectSheet }) => {
  const { context, setContext } = useContext(WorkbookContext);
  const { hideDialog } = useDialog();
  const t = protectionLocale(context);
  const [sheetId] = useState(context.currentSheetId);
  const locked = isSheetProtected(context, sheetId);
  const [stored] = useState<AllowEditRange[]>(
    () => getSheetProtectionSettings(context, sheetId)?.allowRangeList ?? []
  );
  const [ranges, setRanges] = useState(stored);
  const [selected, setSelected] = useState(0);
  const [edit, setEdit] = useState<EditState | null>(null);
  const [busy, setBusy] = useState(false);
  /** The range form shown; another one (or none) drops what it waits for. */
  const form = useRef(0);
  const mounted = useMounted();
  const rowRef = useRef<HTMLTableRowElement>(null);
  const buttonsRef = useRef<HTMLDivElement>(null);
  const refocus = useRef(false);
  useEffect(() => {
    if (!refocus.current || edit) return;
    refocus.current = false;
    (
      rowRef.current ?? buttonsRef.current?.querySelector<HTMLElement>("button")
    )?.focus();
  });

  /** The ranges change with OK (and before Protect Sheet), as in Excel. */
  const saveThen = async (next: () => void) => {
    if (busy) return;
    if (ranges !== stored) {
      let list = ranges;
      if (ranges.some(isPlainPassword)) {
        setBusy(true);
        list = await Promise.all(ranges.map(hashPlainPassword));
        if (!mounted.current) return;
      }
      setContext((ctx: Context) => {
        setAllowEditRanges(ctx, sheetId, list);
      });
    }
    next();
  };
  const closeEditor = () => {
    form.current += 1;
    refocus.current = true;
    setBusy(false);
    setEdit(null);
  };

  const openEditor = (index: number | null) => {
    if (locked || busy) return;
    if (index == null) {
      const sel = context.luckysheet_select_save ?? [];
      let n = ranges.length + 1;
      const taken = new Set(ranges.map((r) => r.name.toLowerCase()));
      while (taken.has(t.defaultRangeName.replace("{n}", `${n}`).toLowerCase()))
        n += 1;
      setEdit({
        index: null,
        name: t.defaultRangeName.replace("{n}", `${n}`),
        sqref: sel.length
          ? `=${protectionRangesToSqref(
              sel.map((s) => ({ row: s.row, column: s.column }))
            ).replace(/ /g, ",")}`
          : "",
        password: "",
        error: "",
      });
    } else {
      const r = ranges[index];
      setEdit({
        index,
        name: r.name,
        sqref: `=${r.sqref.replace(/ /g, ",")}`,
        password: "",
        error: "",
      });
    }
  };

  const commitEdit = async () => {
    if (!edit || busy) return;
    const name = edit.name.trim();
    if (!name) {
      setEdit({ ...edit, error: t.emptyTitle });
      return;
    }
    if (
      ranges.some(
        (r, i) =>
          i !== edit.index && r.name.toLowerCase() === name.toLowerCase()
      )
    ) {
      setEdit({ ...edit, error: t.duplicateTitle });
      return;
    }
    const parsed = parseSqref(edit.sqref);
    if (!parsed || namesOtherSheet(context, sheetId, edit.sqref)) {
      setEdit({ ...edit, error: t.invalidReference });
      return;
    }
    const prev = edit.index == null ? null : ranges[edit.index];
    // the old password stays unless a new one is typed
    let kept: Partial<AllowEditRange> = prev ?? {};
    if (edit.password) {
      setBusy(true);
      const id = form.current;
      const hash = await hashProtectionPassword(edit.password);
      if (!mounted.current || id !== form.current) return;
      kept = { ..._.omit(prev, HASH_FIELDS), ...hash };
    }
    const item: AllowEditRange = {
      ...kept,
      name,
      sqref: protectionRangesToSqref(parsed),
    };
    const next =
      edit.index == null
        ? [...ranges, item]
        : ranges.map((r, i) => (i === edit.index ? item : r));
    setRanges(next);
    setSelected(edit.index ?? next.length - 1);
    closeEditor();
  };

  if (edit) {
    return (
      <DialogShell
        title={edit.index == null ? t.newRangeTitle : t.modifyRangeTitle}
        className="fortune-dt-dialog fortune-protection-dialog"
        data-testid="edit-range-dialog"
        onClose={closeEditor}
        footer={
          <Buttons
            onOk={commitEdit}
            onCancel={closeEditor}
            okText={t.ok}
            cancelText={t.cancel}
            busy={busy}
          />
        }
      >
        <Field label={t.rangeTitle}>
          {(id) => (
            <input
              id={id}
              className="fortune-dt-input"
              // eslint-disable-next-line jsx-a11y/no-autofocus
              autoFocus
              value={edit.name}
              data-testid="range-title"
              onChange={(e) =>
                setEdit({ ...edit, name: e.target.value, error: "" })
              }
            />
          )}
        </Field>
        <Field label={t.refersTo}>
          {(id) => (
            <input
              id={id}
              className="fortune-dt-input"
              value={edit.sqref}
              data-testid="range-refers-to"
              onChange={(e) =>
                setEdit({ ...edit, sqref: e.target.value, error: "" })
              }
            />
          )}
        </Field>
        <Field label={t.rangePassword}>
          {(id) => (
            <input
              id={id}
              className="fortune-dt-input"
              type="password"
              autoComplete="off"
              value={edit.password}
              data-testid="range-password"
              onChange={(e) => setEdit({ ...edit, password: e.target.value })}
            />
          )}
        </Field>
        {edit.error && (
          <div className="fortune-dt-error" role="alert">
            {edit.error}
          </div>
        )}
      </DialogShell>
    );
  }

  const remove = () => {
    if (locked || busy || !ranges[selected]) return;
    const next = ranges.filter((_r, i) => i !== selected);
    setRanges(next);
    setSelected(Math.max(0, Math.min(selected, next.length - 1)));
    refocus.current = true;
  };

  return (
    <DialogShell
      title={t.allowEditRangesTitle}
      className="fortune-dt-dialog fortune-protection-dialog"
      onClose={hideDialog}
      data-testid="allow-edit-ranges-dialog"
      footer={
        <Buttons
          onOk={() => saveThen(hideDialog)}
          onCancel={hideDialog}
          okText={t.ok}
          cancelText={t.cancel}
          busy={busy}
          extra={
            !locked && onProtectSheet ? (
              <Button variant="ghost" onClick={() => saveThen(onProtectSheet)}>
                {t.protectSheet}
              </Button>
            ) : undefined
          }
        />
      }
    >
      <div className="fortune-dt-label">{t.rangesUnlocked}</div>
      <div className="fortune-protection-ranges">
        <div className="fortune-dt-scroll">
          <table className="fortune-dt-table">
            <thead>
              <tr>
                <th>{t.rangeTitle}</th>
                <th>{t.refersTo}</th>
                <th>{t.passwordColumn}</th>
              </tr>
            </thead>
            <tbody>
              {ranges.map((r, i) => (
                <tr
                  key={r.name}
                  ref={i === selected ? rowRef : undefined}
                  className={i === selected ? "selected" : undefined}
                  aria-selected={i === selected}
                  tabIndex={i === selected ? 0 : -1}
                  onClick={() => setSelected(i)}
                  onFocus={() => setSelected(i)}
                  onDoubleClick={() => openEditor(i)}
                  onKeyDown={(e) => {
                    if (moveRowFocus(e)) return;
                    if (e.key === "Enter") {
                      e.preventDefault();
                      openEditor(i);
                    } else if (e.key === "Delete") {
                      e.preventDefault();
                      remove();
                    }
                  }}
                >
                  <td>{r.name}</td>
                  <td>{r.sqref}</td>
                  <td>{hasProtectionPassword(r) ? t.hasPassword : ""}</td>
                </tr>
              ))}
              {ranges.length === 0 && (
                <tr>
                  <td colSpan={3} className="fortune-dt-hint">
                    {t.noRanges}
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
        <div ref={buttonsRef} className="fortune-protection-range-buttons">
          {[
            { text: t.newRange, run: () => openEditor(null), off: locked },
            {
              text: t.modifyRange,
              run: () => openEditor(selected),
              off: locked || !ranges[selected],
            },
            {
              text: t.deleteRange,
              run: remove,
              off: locked || !ranges[selected],
            },
          ].map((b) => (
            <Button
              key={b.text}
              size="sm"
              className="fortune-dt-icon-button"
              disabled={b.off}
              onClick={b.run}
            >
              {b.text}
            </Button>
          ))}
        </div>
      </div>
      {locked && <div className="fortune-dt-hint">{t.sheetIsProtected}</div>}
    </DialogShell>
  );
};
