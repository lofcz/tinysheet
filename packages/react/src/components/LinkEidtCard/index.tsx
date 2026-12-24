import React, {
  useContext,
  useState,
  useMemo,
  useCallback,
  useRef,
  useLayoutEffect,
} from "react";
import {
  commitOpenEdit,
  Context,
  dialogsLocale,
  locale,
  saveHyperlink,
  LinkCardProps,
  removeHyperlink,
  replaceHtml,
  getRangetxt,
  getSheetProtection,
  goToLink,
  isAllowEdit,
  isComposingKey,
  isLinkValid,
  isProtectionActionAllowed,
  normalizeSelection,
  onRangeSelectionModalMoveStart,
} from "@lofcz/tinysheet-core";
import "./index.css";
import _ from "lodash";
import WorkbookContext from "../../context";
import {
  Copy,
  Pencil,
  SquareDashedMousePointer,
  Unlink,
  X,
} from "lucide-react";
import { Button, ICON_STROKE, IconButton } from "../ui";
import type { LucideIcon } from "../ui";
import "../ui/form.css";
import { activateOnKey } from "../SheetOverlay/activateOnKey";
import { frozenOffset } from "../SheetOverlay/frozenOffset";

export const LinkEditCard: React.FC<LinkCardProps> = ({
  r,
  c,
  rc,
  originText,
  originType,
  originAddress,
  isEditing,
  position,
  selectingCellRange,
}) => {
  const { context, setContext, refs } = useContext(WorkbookContext);
  const [linkText, setLinkText] = useState<string>(originText);
  const [linkAddress, setLinkAddress] = useState<string>(originAddress);
  const [linkType, setLinkType] = useState<string>(originType);
  const { insertLink, linkTypeList, button } = locale(context);
  const dt = dialogsLocale(context).titles;
  const lastCell = useRef(
    normalizeSelection(context, [{ row: [r, r], column: [c, c] }])
  );
  const skipCellRangeSet = useRef(true);
  const isLinkAddressValid = isLinkValid(context, linkType, linkAddress);

  const editable =
    isAllowEdit(context, [{ row: [r, r], column: [c, c] }]) &&
    isProtectionActionAllowed(getSheetProtection(context), "insertHyperlinks");
  const offset = frozenOffset(
    context,
    refs.globalCache.freezen?.[context.currentSheetId],
    r,
    c
  );
  const left = position.cellLeft + offset.left;
  const top = position.cellBottom + offset.top;
  // a link shows no hidden sheet; the one it names stays in the list
  const linkSheets = context.luckysheetfile.filter(
    (sheet) => sheet.hide !== 1 || sheet.name === linkAddress
  );

  const tooltip = (
    <div className="validation-input-tip">{isLinkAddressValid.tooltip}</div>
  );

  /** The card goes away: the grid gets the keys back. */
  const leaveCard = useCallback(() => {
    _.set(refs.globalCache, "linkCard.mouseEnter", false);
    refs.cellInput.current?.focus({ preventScroll: true });
  }, [refs.cellInput, refs.globalCache]);

  const hideLinkCard = useCallback(() => {
    leaveCard();
    setContext((draftCtx) => {
      draftCtx.linkCard = undefined;
    });
  }, [leaveCard, setContext]);

  /**
   * Runs `action` with the cell's edit entered first; nothing more when that
   * went back to another sheet (a formula pointed at this one).
   */
  const withoutEdit = (action: (ctx: Context) => void) =>
    setContext((draftCtx) => {
      const sheetId = draftCtx.currentSheetId;
      commitOpenEdit(draftCtx);
      if (draftCtx.currentSheetId === sheetId) action(draftCtx);
    });

  const saveLink = () => {
    if (!isLinkAddressValid.isValid) return;
    leaveCard();
    setContext((draftCtx) =>
      saveHyperlink(draftCtx, r, c, linkText, linkType, linkAddress)
    );
  };

  const setRangeModalVisible = useCallback(
    (visible: boolean) =>
      setContext((draftCtx) => {
        draftCtx.luckysheet_select_save! = lastCell.current!;
        if (draftCtx.linkCard != null)
          draftCtx.linkCard.selectingCellRange = visible;
      }),
    [setContext]
  );

  const containerEvent = useMemo(
    () => ({
      onMouseEnter: () => _.set(refs.globalCache, "linkCard.mouseEnter", true),
      onMouseLeave: () => _.set(refs.globalCache, "linkCard.mouseEnter", false),
      onMouseDown: (e: React.MouseEvent<HTMLDivElement, MouseEvent>) =>
        e.stopPropagation(),
      onMouseMove: (e: React.MouseEvent<HTMLDivElement, MouseEvent>) =>
        e.stopPropagation(),
      onMouseUp: (e: React.MouseEvent<HTMLDivElement, MouseEvent>) =>
        e.stopPropagation(),
      onKeyDown: (e: React.KeyboardEvent<HTMLDivElement>) =>
        e.stopPropagation(),
      onDoubleClick: (e: React.MouseEvent<HTMLDivElement, MouseEvent>) =>
        e.stopPropagation(),
    }),
    [refs.globalCache]
  );

  const renderBottomButton = useCallback(
    (onOk: () => void, onCancel: () => void) => (
      <div className="ts-dialog-footer">
        <Button variant="secondary" onClick={onCancel}>
          {button.cancel}
        </Button>
        <Button variant="primary" onClick={onOk}>
          {button.confirm}
        </Button>
      </div>
    ),
    [button]
  );

  const cardText = dialogsLocale(context).linkCard;
  const renderToolbarButton = useCallback(
    (icon: LucideIcon, label: string, onClick: () => void) => (
      <IconButton icon={icon} label={label} size="sm" onClick={onClick} />
    ),
    []
  );

  useLayoutEffect(() => {
    setLinkAddress(originAddress);
    setLinkText(originText);
    setLinkType(originType);
  }, [rc, originAddress, originText, originType]);

  useLayoutEffect(() => {
    if (selectingCellRange) {
      skipCellRangeSet.current = true;
    }
  }, [selectingCellRange]);

  useLayoutEffect(() => {
    if (skipCellRangeSet.current) {
      skipCellRangeSet.current = false;
      return;
    }
    if (selectingCellRange) {
      const len = _.size(context.luckysheet_select_save);
      if (len > 0) {
        setLinkAddress(
          getRangetxt(
            context,
            context.currentSheetId,
            context.luckysheet_select_save![len - 1],
            ""
          )
        );
      }
    }
  }, [context, selectingCellRange]);

  if (!isEditing) {
    const openLink = () => {
      leaveCard();
      withoutEdit((draftCtx) =>
        goToLink(
          draftCtx,
          r,
          c,
          linkType,
          linkAddress,
          refs.scrollbarX.current!,
          refs.scrollbarY.current!
        )
      );
    };
    return (
      <div
        {...containerEvent}
        onKeyDown={(e) => {
          e.stopPropagation();
        }}
        className="fortune-link-modify-modal link-toolbar"
        style={{ left: left + 20, top }}
      >
        <div
          className="link-content"
          role="link"
          onClick={openLink}
          onKeyDown={activateOnKey(openLink)}
          tabIndex={0}
        >
          {linkType === "webpage"
            ? insertLink.openLink
            : replaceHtml(insertLink.goTo, { linkAddress })}
        </div>
        {context.allowEdit === true && <div className="divider" />}
        {context.allowEdit === true &&
          linkType === "webpage" &&
          renderToolbarButton(Copy, cardText.copy, () => {
            navigator.clipboard?.writeText(originAddress).catch(() => {});
            hideLinkCard();
          })}
        {editable &&
          renderToolbarButton(Pencil, cardText.edit, () =>
            withoutEdit((draftCtx) => {
              if (draftCtx.linkCard != null && draftCtx.allowEdit) {
                draftCtx.linkCard.isEditing = true;
              }
            })
          )}
        {editable && <div className="divider" />}
        {editable &&
          renderToolbarButton(Unlink, cardText.remove, () => {
            leaveCard();
            withoutEdit((draftCtx) => {
              removeHyperlink(draftCtx, r, c);
            });
          })}
      </div>
    );
  }

  const confirmRange = () => {
    if (isLinkAddressValid.isValid) setRangeModalVisible(false);
  };
  const cancelRange = () => {
    setLinkAddress(originAddress);
    setRangeModalVisible(false);
  };

  return selectingCellRange ? (
    <div
      className="ts-dialog fortune-link-modify-modal range-selection-modal"
      role="dialog"
      aria-label={insertLink.selectCellRange}
      style={{ left, top: top + 5 }}
      {..._.omit(containerEvent, ["onMouseDown", "onMouseMove", "onMouseUp"])}
      onMouseDown={(e) => {
        const { nativeEvent } = e;
        onRangeSelectionModalMoveStart(context, refs.globalCache, nativeEvent);
        e.stopPropagation();
      }}
      onKeyDown={(e) => {
        e.stopPropagation();
        if (isComposingKey(e.nativeEvent)) return;
        if (e.key === "Escape") {
          e.preventDefault();
          cancelRange();
        } else if (e.key === "Enter" && e.target instanceof HTMLInputElement) {
          e.preventDefault();
          confirmRange();
        }
      }}
    >
      <div className="ts-dialog-header">
        <h2 className="ts-dialog-title modal-title">
          {insertLink.selectCellRange}
        </h2>
        <button
          type="button"
          className="ts-dialog-close"
          aria-label={button.close}
          title={button.close}
          onClick={cancelRange}
        >
          <X size={16} strokeWidth={ICON_STROKE} aria-hidden />
        </button>
      </div>
      <input
        {..._.omit(containerEvent, ["onKeyDown"])}
        // eslint-disable-next-line jsx-a11y/no-autofocus
        autoFocus
        className={`range-selection-input ${
          !linkAddress || isLinkAddressValid.isValid ? "" : "error-input"
        }`}
        placeholder={insertLink.cellRangePlaceholder}
        onChange={(e) => setLinkAddress(e.target.value)}
        value={linkAddress}
      />
      {tooltip}
      <div className="modal-footer">
        {renderBottomButton(confirmRange, cancelRange)}
      </div>
    </div>
  ) : (
    <div
      className="ts-dialog fortune-link-modify-modal fortune-link-dialog"
      role="dialog"
      aria-labelledby="fortune-link-dialog-title"
      style={{
        left: left + 20,
        top,
      }}
      {...containerEvent}
      onKeyDown={(e) => {
        e.stopPropagation();
        if (isComposingKey(e.nativeEvent)) return;
        if (e.key === "Escape") {
          e.preventDefault();
          hideLinkCard();
        } else if (e.key === "Enter" && e.target instanceof HTMLInputElement) {
          e.preventDefault();
          saveLink();
        }
      }}
    >
      <div className="ts-dialog-header">
        <h2 className="ts-dialog-title" id="fortune-link-dialog-title">
          {originAddress ? dt.editHyperlink : dt.hyperlink}
        </h2>
        <button
          type="button"
          className="ts-dialog-close"
          aria-label={button.close}
          title={button.close}
          onClick={hideLinkCard}
        >
          <X size={16} strokeWidth={ICON_STROKE} aria-hidden />
        </button>
      </div>
      <div className="fortune-link-modify-line">
        <div className="fortune-link-modify-title">{insertLink.linkText}</div>
        <input
          className="fortune-link-modify-input"
          spellCheck="false"
          // eslint-disable-next-line jsx-a11y/no-autofocus
          autoFocus
          value={linkText}
          onChange={(e) => setLinkText(e.target.value)}
        />
      </div>
      <div className="fortune-link-modify-line">
        <div className="fortune-link-modify-title">{insertLink.linkType}</div>
        <select
          className="fortune-link-modify-select"
          value={linkType}
          onChange={(e) => {
            if (e.target.value === "sheet") {
              const first = linkSheets[0]?.name ?? "";
              if (!linkText) setLinkText(first);
              setLinkAddress(first);
            } else {
              setLinkAddress("");
            }
            if (e.target.value === "cellrange") setRangeModalVisible(true);
            setLinkType(e.target.value);
          }}
        >
          {linkTypeList.map((type) => (
            <option key={type.value} value={type.value}>
              {type.text}
            </option>
          ))}
        </select>
      </div>
      <div className="fortune-link-modify-line">
        {linkType === "webpage" && (
          <>
            <div className="fortune-link-modify-title">
              {insertLink.linkAddress}
            </div>
            <input
              className={`fortune-link-modify-input ${
                !linkAddress || isLinkAddressValid.isValid ? "" : "error-input"
              }`}
              spellCheck="false"
              value={linkAddress}
              onChange={(e) => setLinkAddress(e.target.value)}
            />
            {tooltip}
          </>
        )}
        {linkType === "cellrange" && (
          <>
            <div className="fortune-link-modify-title">
              {insertLink.linkCell}
            </div>
            <input
              className={`fortune-link-modify-input ${
                !linkAddress || isLinkAddressValid.isValid ? "" : "error-input"
              }`}
              spellCheck="false"
              value={linkAddress}
              onChange={(e) => setLinkAddress(e.target.value)}
            />
            <button
              type="button"
              className="fortune-link-modify-cell-selector"
              aria-label={insertLink.selectCellRange}
              title={insertLink.selectCellRange}
              onClick={() => setRangeModalVisible(true)}
            >
              <SquareDashedMousePointer
                size={16}
                strokeWidth={ICON_STROKE}
                aria-hidden
              />
            </button>
            {tooltip}
          </>
        )}
        {linkType === "sheet" && (
          <>
            <div className="fortune-link-modify-title">
              {insertLink.linkSheet}
            </div>
            <select
              className="fortune-link-modify-select"
              onChange={(e) => {
                if (!linkText) setLinkText(e.target.value);
                setLinkAddress(e.target.value);
              }}
              value={linkAddress}
            >
              {linkSheets.map((sheet) => (
                <option key={sheet.id} value={sheet.name}>
                  {sheet.name}
                </option>
              ))}
            </select>
            {tooltip}
          </>
        )}
      </div>
      <div className="modal-footer">
        {renderBottomButton(saveLink, hideLinkCard)}
      </div>
    </div>
  );
};

export default LinkEditCard;
