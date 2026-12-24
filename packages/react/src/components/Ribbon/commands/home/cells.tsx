/**
 * Home › Cells: Insert and Delete (split: cells…, sheet rows, sheet
 * columns, sheet) and Format (row height, AutoFit, column width, hide &
 * unhide, rename / move / tab colour of the sheet, protection, Format
 * Cells…). Insert / Delete reuse the context menu's runner and dialogs.
 */
import React, { useContext, useEffect, useRef, useState } from "react";
import {
  BetweenHorizontalStart,
  BetweenVerticalStart,
  Eye,
  FilePlus2,
  FileX,
  Grid2x2Plus,
  Grid2x2X,
  MoveVertical,
  MoveHorizontal,
  Palette,
  Pencil,
  Rows3,
  Columns3,
  Settings2,
  ArrowRightLeft,
  ShieldCheck,
} from "lucide-react";
import {
  addSheet,
  applyFormatCells,
  autofitColumns,
  autofitRows,
  Context,
  deleteSheet,
  getGroupedSheetIds,
  getSheetIndex,
  getSheetProtection,
  hideSelected,
  hideSheets,
  isProtectionActionAllowed,
  isSheetProtected,
  locale,
  moveSheet,
  openFormatCells,
  renameSheet,
  setSheetTabColor,
  sheetNameErrorMessage,
  showSelected,
  validateSheetName,
  withUndoGroup,
} from "@lofcz/tinysheet-core";
import _ from "lodash";
import { ModalContext } from "../../../../context/modal";
import {
  Button,
  DialogShell,
  Input,
  LargeButton,
  MenuButton,
  MenuItem,
  SplitButton,
} from "../../../ui";
import {
  InsertDeleteDialog,
  SizeDialog,
  useInsertDeleteRunner,
} from "../../../ContextMenu/dialogs";
import { MoveOrCopyDialog, UnhideDialog } from "../../../SheetTab/SheetDialogs";
import { activateSheetTab } from "../../../SheetTab/activate";
import { ProtectSheetDialog, useUnprotect } from "../../../Protection";
import type { RibbonCommandProps } from "../../registry";
import { shortcutText } from "../helpers";
import { ColorPanel } from "./ColorPanel";
import { Home, useHome } from "./shared";

type Range = { row: number[]; column: number[] };

/** What a selection spans: whole rows, whole columns or cells. */
function selectionKind(ctx: Context): "row" | "column" | "cells" {
  const sel = ctx.luckysheet_select_save ?? [];
  if (sel.length === 0) return "cells";
  if (sel.every((s) => s.row_select && !s.column_select)) return "row";
  if (sel.every((s) => s.column_select && !s.row_select)) return "column";
  return "cells";
}

const rangesOf = (ctx: Context): Range[] =>
  (ctx.luckysheet_select_save ?? []).map(({ row, column }) => ({
    row,
    column,
  }));

/** The rows (columns) the ranges touch, in order. */
const indexes = (ranges: Range[], type: "row" | "column") =>
  _.sortBy(_.uniq(ranges.flatMap((s) => _.range(s[type][0], s[type][1] + 1))));

/** Those rows (columns) as blocks without a gap. */
function blocks(ranges: Range[], type: "row" | "column") {
  const out: [number, number][] = [];
  _.sortBy(ranges, (s) => s[type][0]).forEach((s) => {
    const [a, b] = s[type];
    const last = out[out.length - 1];
    if (last && a <= last[1] + 1) last[1] = Math.max(last[1], b);
    else out.push([a, b]);
  });
  return out;
}

/** Insert Sheet: a new sheet before the active one, made active (Excel). */
function insertSheet(home: Home) {
  const { settings, refs } = home.h;
  home.run(
    (ctx) => {
      const before = ctx.currentSheetId;
      const count = ctx.luckysheetfile.length;
      addSheet(ctx, settings);
      if (ctx.luckysheetfile.length === count) return;
      const added = ctx.luckysheetfile[ctx.luckysheetfile.length - 1];
      if (!added?.id) return;
      moveSheet(ctx, added.id, before);
      activateSheetTab(ctx, added.id, refs.globalCache);
    },
    { addSheetOp: true }
  );
}

/** The sheets a sheet command applies to: the selected tabs (Excel). */
function targetSheets(ctx: Context) {
  const grouped = getGroupedSheetIds(ctx);
  return grouped.length > 0 ? grouped : [ctx.currentSheetId];
}

/** Whether a visible sheet is left without the target sheets. */
const leavesSheet = (ctx: Context) =>
  ctx.luckysheetfile.filter((s) => s.hide !== 1).length >
  targetSheets(ctx).length;

function deleteActiveSheets(home: Home) {
  if (!leavesSheet(home.context)) return;
  const ids = targetSheets(home.context);
  withUndoGroup(home.h.refs.globalCache, () =>
    ids.forEach((id) =>
      home.run(
        (ctx) => {
          deleteSheet(ctx, id);
        },
        { deleteSheetOp: { id } }
      )
    )
  );
}

function useInsertDelete(mode: "insert" | "delete") {
  const home = useHome();
  const { showModal } = useContext(ModalContext);
  const runner = useInsertDeleteRunner();
  const run = (
    choice:
      | "entireRow"
      | "entireColumn"
      | "shiftDown"
      | "shiftRight"
      | "shiftUp"
      | "shiftLeft"
  ) => {
    const ranges = rangesOf(home.context);
    if (ranges.length === 0) return;
    home.h.focusSheet();
    if (choice !== "entireRow" && choice !== "entireColumn") {
      if (ranges.length === 1) runner(mode, choice, ranges[0]);
      else home.alert(locale(home.context).drag.noMulti);
      return;
    }
    const type = choice === "entireRow" ? "row" : "column";
    // from the end, so the blocks before keep their place
    const spans = blocks(ranges, type)
      .reverse()
      .map((span) => ({ ...ranges[0], [type]: span }));
    withUndoGroup(home.h.refs.globalCache, () => runner(mode, choice, spans));
  };
  const dialog = () => {
    const [range] = rangesOf(home.context);
    if (!range) return;
    showModal(<InsertDeleteDialog mode={mode} range={range} />);
  };
  /** The main button: rows / columns when they are selected, else cells. */
  const main = () => {
    const kind = selectionKind(home.context);
    if (kind === "row") run("entireRow");
    else if (kind === "column") run("entireColumn");
    else run(mode === "insert" ? "shiftDown" : "shiftUp");
  };
  return { home, run, dialog, main };
}

export const InsertCommand: React.FC<RibbonCommandProps> = ({ size }) => {
  const { home, run, dialog, main } = useInsertDelete("insert");
  const { t } = home;
  const multi = (home.context.luckysheet_select_save?.length ?? 0) > 1;
  const menu: MenuItem[] = [
    {
      id: "insert-cells",
      label: t.insertCells,
      icon: Grid2x2Plus,
      shortcut: shortcutText("Ctrl+Shift+="),
      disabled: multi,
      onSelect: dialog,
    },
    {
      id: "insert-rows",
      label: t.insertRows,
      icon: BetweenHorizontalStart,
      onSelect: () => run("entireRow"),
    },
    {
      id: "insert-columns",
      label: t.insertColumns,
      icon: BetweenVerticalStart,
      onSelect: () => run("entireColumn"),
    },
    { type: "separator" },
    {
      id: "insert-sheet",
      label: t.insertSheet,
      icon: FilePlus2,
      shortcut: shortcutText("Shift+F11"),
      onSelect: () => insertSheet(home),
    },
  ];
  const Comp = size === "small" ? SplitButton : LargeButton;
  return (
    <Comp
      icon={Grid2x2Plus}
      label={t.insert}
      description={t.insertDescription}
      disabled={!home.editable}
      onClick={main}
      menu={menu}
    />
  );
};

export const DeleteCommand: React.FC<RibbonCommandProps> = ({ size }) => {
  const { home, run, dialog, main } = useInsertDelete("delete");
  const { t } = home;
  const multi = (home.context.luckysheet_select_save?.length ?? 0) > 1;
  const menu: MenuItem[] = [
    {
      id: "delete-cells",
      label: t.deleteCells,
      icon: Grid2x2X,
      shortcut: shortcutText("Ctrl+-"),
      disabled: multi,
      onSelect: dialog,
    },
    {
      id: "delete-rows",
      label: t.deleteRows,
      icon: Rows3,
      onSelect: () => run("entireRow"),
    },
    {
      id: "delete-columns",
      label: t.deleteColumns,
      icon: Columns3,
      onSelect: () => run("entireColumn"),
    },
    { type: "separator" },
    {
      id: "delete-sheet",
      label: t.deleteSheet,
      icon: FileX,
      disabled: !leavesSheet(home.context),
      onSelect: () => deleteActiveSheets(home),
    },
  ];
  const Comp = size === "small" ? SplitButton : LargeButton;
  return (
    <Comp
      icon={Grid2x2X}
      label={t.delete}
      description={t.deleteDescription}
      disabled={!home.editable}
      onClick={main}
      menu={menu}
    />
  );
};

/** Rename Sheet when the sheet tab cannot be edited in place. */
const RenameSheetDialog: React.FC<{ sheetId: string; name: string }> = ({
  sheetId,
  name,
}) => {
  const home = useHome();
  const { hideModal } = useContext(ModalContext);
  const { t } = home;
  const [value, setValue] = useState(name);
  const ref = useRef<HTMLInputElement>(null);
  useEffect(() => {
    ref.current?.focus();
    ref.current?.select();
  }, []);
  const error = validateSheetName(home.context, value, sheetId);
  const close = () => {
    hideModal();
    home.h.focusSheet();
  };
  const ok = () => {
    if (error) return;
    close();
    home.run((ctx) => {
      renameSheet(ctx, sheetId, value);
    });
  };
  return (
    <DialogShell
      title={t.renameSheetTitle}
      width={340}
      onClose={close}
      onConfirm={ok}
      footer={
        <>
          <Button onClick={close}>{t.cancel}</Button>
          <Button variant="primary" disabled={!!error} onClick={ok}>
            {t.ok}
          </Button>
        </>
      }
    >
      <Input
        ref={ref}
        aria-label={t.sheetName}
        value={value}
        invalid={!!error}
        maxLength={31}
        onChange={(e) => setValue(e.target.value)}
      />
      {error && value !== name && (
        <div className="ts-home-error" role="alert">
          {sheetNameErrorMessage(home.context, error)}
        </div>
      )}
    </DialogShell>
  );
};

export const FormatCommand: React.FC<RibbonCommandProps> = ({ size }) => {
  const home = useHome();
  const { t, h, context } = home;
  const { showModal } = useContext(ModalContext);
  const unprotect = useUnprotect();
  const sheetIndex = getSheetIndex(context, context.currentSheetId);
  const sheet = sheetIndex == null ? null : context.luckysheetfile[sheetIndex];
  const protectedSheet = isSheetProtected(context);
  const visible = context.luckysheetfile.filter((s) => s.hide !== 1);
  const hiddenSheets = context.luckysheetfile.length - visible.length;
  const ranges = rangesOf(context);
  const protection = getSheetProtection(context);
  const canSize = {
    row: isProtectionActionAllowed(protection, "formatRows"),
    column: isProtectionActionAllowed(protection, "formatColumns"),
  };
  const locked = `${home.cell?.lo ?? 1}` !== "0";

  const size_ = (type: "row" | "column") => () => {
    const targets = indexes(ranges, type);
    if (targets.length === 0) return;
    const cfg = sheet?.config || {};
    const sizes = _.uniq(
      targets.map((i) =>
        type === "row"
          ? (cfg.rowlen?.[i] ?? context.defaultrowlen)
          : (cfg.columnlen?.[i] ?? context.defaultcollen)
      )
    );
    showModal(
      <SizeDialog
        type={type}
        targets={targets}
        initial={sizes.length === 1 ? Math.round(sizes[0]) : ""}
      />
    );
  };
  const autofit = (type: "row" | "column") => () => {
    const targets = indexes(ranges, type);
    if (targets.length === 0) return;
    home.run((ctx) =>
      (type === "row" ? autofitRows : autofitColumns)(ctx, targets)
    );
  };
  const hide = (type: "row" | "column", on: boolean) => () =>
    home.run((ctx) => {
      (on ? hideSelected : showSelected)(ctx, type);
    });
  const rename = () => {
    if (!sheet?.id) return;
    const tab = Array.from(
      h.refs.workbookContainer.current?.querySelectorAll<HTMLElement>(
        "[data-sheet-id]"
      ) ?? []
    ).find((el) => el.dataset.sheetId === sheet.id);
    if (tab) {
      // the tab's own in-place editor, like Excel
      tab.dispatchEvent(
        new MouseEvent("dblclick", { bubbles: true, cancelable: true })
      );
      return;
    }
    showModal(<RenameSheetDialog sheetId={sheet.id} name={sheet.name} />);
  };

  const menu: MenuItem[] = [
    { type: "header", label: t.cellSize },
    {
      id: "format-row-height",
      label: t.rowHeight,
      icon: MoveVertical,
      disabled: !ranges.length || !canSize.row,
      onSelect: size_("row"),
    },
    {
      id: "format-autofit-rows",
      label: t.autofitRowHeight,
      disabled: !ranges.length || !canSize.row,
      onSelect: autofit("row"),
    },
    {
      id: "format-column-width",
      label: t.columnWidth,
      icon: MoveHorizontal,
      disabled: !ranges.length || !canSize.column,
      onSelect: size_("column"),
    },
    {
      id: "format-autofit-columns",
      label: t.autofitColumnWidth,
      disabled: !ranges.length || !canSize.column,
      onSelect: autofit("column"),
    },
    { type: "header", label: t.visibility },
    {
      id: "format-hide-unhide",
      label: t.hideUnhide,
      icon: Eye,
      children: [
        {
          id: "hide-rows",
          label: t.hideRows,
          disabled: !canSize.row,
          onSelect: hide("row", true),
        },
        {
          id: "hide-columns",
          label: t.hideColumns,
          disabled: !canSize.column,
          onSelect: hide("column", true),
        },
        {
          id: "hide-sheet",
          label: t.hideSheet,
          disabled: !leavesSheet(context),
          onSelect: () =>
            home.run((ctx) => {
              hideSheets(ctx, targetSheets(ctx));
            }),
        },
        { type: "separator" },
        {
          id: "unhide-rows",
          label: t.unhideRows,
          disabled: !canSize.row,
          onSelect: hide("row", false),
        },
        {
          id: "unhide-columns",
          label: t.unhideColumns,
          disabled: !canSize.column,
          onSelect: hide("column", false),
        },
        {
          id: "unhide-sheet",
          label: t.unhideSheet,
          disabled: hiddenSheets === 0,
          onSelect: () => h.showDialog(<UnhideDialog />),
        },
      ],
    },
    { type: "header", label: t.organizeSheets },
    {
      id: "format-rename-sheet",
      label: t.renameSheet,
      icon: Pencil,
      onSelect: rename,
    },
    {
      id: "format-move-sheet",
      label: t.moveCopySheet,
      icon: ArrowRightLeft,
      disabled: !sheet,
      onSelect: () =>
        sheet &&
        h.showDialog(
          <MoveOrCopyDialog sheet={sheet} group={getGroupedSheetIds(context)} />
        ),
    },
    {
      id: "format-tab-color",
      label: t.tabColor,
      icon: Palette,
      children: [
        {
          type: "custom",
          id: "tab-color-panel",
          render: (close) => (
            <ColorPanel
              t={t}
              value={sheet?.color}
              reset={{ label: t.noColor, kind: "none" }}
              onPick={(color) =>
                home.run((ctx) =>
                  setSheetTabColor(ctx, targetSheets(ctx), color ?? undefined)
                )
              }
              close={close}
            />
          ),
        },
      ],
    },
    { type: "header", label: t.protection },
    {
      id: "format-protect-sheet",
      label: protectedSheet ? t.unprotectSheet : t.protectSheet,
      icon: ShieldCheck,
      onSelect: () => {
        if (protectedSheet) unprotect("sheet");
        else h.showDialog(<ProtectSheetDialog />);
      },
    },
    {
      id: "format-lock-cell",
      label: t.lockCell,
      checked: locked,
      // what is locked cannot change while the sheet is protected (Excel)
      disabled: protectedSheet,
      onSelect: () =>
        home.run((ctx) => applyFormatCells(ctx, { locked: !locked })),
    },
    {
      id: "format-cells",
      label: t.formatCells,
      icon: Settings2,
      shortcut: shortcutText(t.formatCellsShortcut),
      onSelect: () =>
        home.run((ctx) => openFormatCells(ctx, "number"), { noHistory: true }),
    },
  ];
  const Comp = size === "small" ? MenuButton : LargeButton;
  return (
    <Comp
      icon={Settings2}
      label={t.format}
      description={t.formatDescription}
      disabled={!home.editable}
      menu={menu}
    />
  );
};
