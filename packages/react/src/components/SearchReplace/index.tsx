import {
  Context,
  dialogsLocale,
  locale,
  findAllMatches,
  findNextMatch,
  getFlowdata,
  getNextMatch,
  FindMatch,
  FindOptions,
  isComposingKey,
  replaceAllMatches,
  replaceHtml,
  replaceNextMatch,
  selectMatch,
  shortcutLetter,
} from "@lofcz/tinysheet-core";
import React, {
  useContext,
  useState,
  useCallback,
  useEffect,
  useMemo,
  useRef,
} from "react";
import _ from "lodash";
import WorkbookContext from "../../context";
import { X } from "lucide-react";
import { Button, ICON_STROKE, Tabs } from "../ui";
import "../ui/form.css";
import { useAlert } from "../../hooks/useAlert";
import { SearchResults } from "./Results";
import { commitPendingEdit } from "../SheetTab/activate";
import { useDialogBehavior } from "../../hooks/useDialogBehavior";
import "./index.css";

type Options = Required<
  Pick<
    FindOptions,
    "matchCase" | "matchEntire" | "scope" | "searchBy" | "lookIn"
  >
>;

const DEFAULT_OPTIONS: Options = {
  matchCase: false,
  matchEntire: false,
  scope: "sheet",
  searchBy: "rows",
  lookIn: "formulas",
};

type Remembered = {
  searchText: string;
  replaceText: string;
  options: Options;
  showOptions: boolean;
};

const SearchReplace: React.FC<{
  getContainer: () => HTMLDivElement;
}> = ({ getContainer }) => {
  const { context, setContext, refs } = useContext(WorkbookContext);
  const { findAndReplace, button } = locale(context);
  // Excel keeps what was typed and the options between openings
  const remembered = _.get(
    refs.globalCache as unknown as Record<string, unknown>,
    "searchDialog.remembered"
  ) as Remembered | undefined;
  const [searchText, setSearchText] = useState(remembered?.searchText ?? "");
  const [replaceText, setReplaceText] = useState(remembered?.replaceText ?? "");
  const [options, setOptions] = useState<Options>(
    remembered?.options ?? DEFAULT_OPTIONS
  );
  const [showOptions, setShowOptions] = useState<boolean>(
    remembered?.showOptions ?? false
  );
  const [showReplace, setShowReplace] = useState(!!context.showReplace);
  const [results, setResults] = useState<FindMatch[]>([]);
  const [selected, setSelected] = useState<string>();
  const [status, setStatus] = useState("");
  const { showAlert } = useAlert();
  const findInput = useRef<HTMLInputElement>(null);
  const dialogRef = useRef<HTMLDivElement>(null);
  // modeless, as in Excel: the sheet stays usable, Tab cycles in the dialog
  useDialogBehavior(dialogRef, {
    modal: false,
    getDragTarget: () => dialogRef.current,
  });

  useEffect(() => {
    setShowReplace(!!context.showReplace);
    findInput.current?.focus();
    findInput.current?.select();
  }, [context.showReplace]);

  useEffect(() => {
    _.set(refs.globalCache, "searchDialog.remembered", {
      searchText,
      replaceText,
      options,
      showOptions,
    });
  }, [options, refs.globalCache, replaceText, searchText, showOptions]);

  // Ctrl+F and Ctrl+H with the dialog open: its Find or Replace tab
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (!(e.ctrlKey || e.metaKey) || e.altKey || e.shiftKey) return;
      const letter = shortcutLetter(e);
      if (letter !== "f" && letter !== "h") return;
      const target = e.target as Node;
      if (
        !dialogRef.current?.contains(target) &&
        target !== refs.cellInput.current
      ) {
        return;
      }
      e.preventDefault();
      e.stopPropagation();
      setShowReplace(letter === "h");
      findInput.current?.focus();
      findInput.current?.select();
    };
    document.addEventListener("keydown", onKeyDown, true);
    return () => document.removeEventListener("keydown", onKeyDown, true);
  }, [refs.cellInput]);

  // Replace only looks in formulas (as in Excel)
  const effective: Options = useMemo(
    () => (showReplace ? { ...options, lookIn: "formulas" } : options),
    [options, showReplace]
  );

  const closeDialog = useCallback(() => {
    _.set(refs.globalCache, "searchDialog.mouseEnter", false);
    setContext((draftCtx) => {
      draftCtx.showSearch = false;
      draftCtx.showReplace = false;
    });
    // give the keyboard back to the sheet
    setTimeout(() => refs.cellInput.current?.focus());
  }, [refs.cellInput, refs.globalCache, setContext]);

  const setOption = useCallback(
    <K extends keyof Options>(key: K, value: Options[K]) =>
      setOptions((o) => ({ ...o, [key]: value })),
    []
  );

  /** The sheet can be edited beside the dialog: its commands end the edit. */
  const run = useCallback(
    (command: (ctx: Context) => void) =>
      setContext((ctx) => {
        commitPendingEdit(ctx, refs.cellInput.current);
        command(ctx);
      }),
    [refs.cellInput, setContext]
  );

  const matchKey = (m: { sheetId: string; r: number; c: number }) =>
    `${m.sheetId}:${m.r}:${m.c}`;

  const notFound = useCallback(() => {
    setStatus(findAndReplace.noFindTip);
  }, [findAndReplace.noFindTip]);

  const onFindNext = useCallback(
    (backwards = false) => {
      if (!searchText) {
        setStatus(findAndReplace.searchInputTip);
        return;
      }
      if (!getNextMatch(context, searchText, effective, backwards)) {
        notFound();
        return;
      }
      setStatus("");
      run((ctx) => {
        findNextMatch(ctx, searchText, effective, backwards);
      });
    },
    [
      context,
      effective,
      findAndReplace.searchInputTip,
      notFound,
      searchText,
      run,
    ]
  );

  const onFindAll = useCallback(() => {
    if (!searchText) {
      setStatus(findAndReplace.searchInputTip);
      return;
    }
    const found = findAllMatches(context, searchText, effective);
    setResults(found);
    setSelected(undefined);
    if (found.length === 0) {
      notFound();
      return;
    }
    setStatus(replaceHtml(findAndReplace.foundCount, { count: found.length }));
    setSelected(matchKey(found[0]));
    run((ctx) => {
      selectMatch(ctx, found[0]);
    });
  }, [
    context,
    effective,
    findAndReplace.foundCount,
    findAndReplace.searchInputTip,
    notFound,
    searchText,
    run,
  ]);

  /** Selects a result; those whose cell was deleted since leave the list. */
  const onSelectResult = useCallback(
    (match: FindMatch) => {
      const exists = ({ sheetId, r, c }: FindMatch) =>
        getFlowdata(context, sheetId)?.[r]?.[c] !== undefined;
      if (!exists(match)) {
        setResults((list) => list.filter(exists));
        return;
      }
      run((ctx) => {
        selectMatch(ctx, match);
      });
      setSelected(matchKey(match));
    },
    [context, run]
  );

  const onReplace = useCallback(() => {
    if (context.allowEdit === false) {
      setStatus(findAndReplace.modeTip);
      return;
    }
    if (!searchText) {
      setStatus(findAndReplace.searchInputTip);
      return;
    }
    if (!getNextMatch(context, searchText, effective)) {
      notFound();
      return;
    }
    setStatus("");
    setResults([]);
    run((ctx) => {
      replaceNextMatch(ctx, searchText, replaceText, effective);
    });
  }, [
    context,
    effective,
    findAndReplace.modeTip,
    findAndReplace.searchInputTip,
    notFound,
    replaceText,
    searchText,
    run,
  ]);

  const onReplaceAll = useCallback(() => {
    if (context.allowEdit === false) {
      setStatus(findAndReplace.modeTip);
      return;
    }
    if (!searchText) {
      setStatus(findAndReplace.searchInputTip);
      return;
    }
    setResults([]);
    if (findAllMatches(context, searchText, effective).length === 0) {
      notFound();
      return;
    }
    let count = 0;
    // one context update: Replace All is a single undo step
    run((ctx) => {
      count = replaceAllMatches(ctx, searchText, replaceText, effective);
    });
    // (React has run the update by then)
    setTimeout(() => {
      const msg = replaceHtml(findAndReplace.replacedCount, { count });
      setStatus(msg);
      // nothing replaced: the protection has its own message
      if (count > 0) showAlert(msg);
    });
  }, [
    context,
    effective,
    findAndReplace.modeTip,
    findAndReplace.replacedCount,
    findAndReplace.searchInputTip,
    notFound,
    replaceText,
    searchText,
    run,
    showAlert,
  ]);

  const onInputKeyDown = useCallback(
    (e: React.KeyboardEvent<HTMLInputElement>) => {
      e.stopPropagation();
      if (isComposingKey(e.nativeEvent)) return;
      if (e.key === "Enter") {
        e.preventDefault();
        onFindNext(e.shiftKey);
      } else if (e.key === "Escape") {
        e.preventDefault();
        closeDialog();
      }
    },
    [closeDialog, onFindNext]
  );

  const getInitialPosition = useCallback((container: HTMLDivElement) => {
    const rect = container.getBoundingClientRect();
    return {
      left: Math.max(0, (rect.width - 660) / 2),
      top: Math.max(0, (rect.height - 260) / 3),
    };
  }, []);

  const [initialPosition] = useState(() => getInitialPosition(getContainer()));

  const actionButton = (
    id: string,
    label: string,
    onClick: () => void,
    primary = false
  ) => (
    <Button
      id={id}
      variant={primary ? "primary" : "secondary"}
      onClick={onClick}
    >
      {label}
    </Button>
  );

  return (
    // eslint-disable-next-line jsx-a11y/no-noninteractive-element-interactions
    <div
      ref={dialogRef}
      id="fortune-search-replace"
      className="ts-dialog fortune-search-replace"
      role="dialog"
      aria-labelledby="fortune-search-replace-title"
      style={initialPosition}
      onMouseEnter={() => {
        _.set(refs.globalCache, "searchDialog.mouseEnter", true);
      }}
      onMouseLeave={() => {
        _.set(refs.globalCache, "searchDialog.mouseEnter", false);
      }}
      onMouseDown={(e) => e.stopPropagation()}
      onKeyDown={(e) => {
        e.stopPropagation();
        if (e.key === "Escape") closeDialog();
      }}
    >
      {/* the title bar moves the (modeless) dialog (useDialogBehavior) */}
      <div className="ts-dialog-header" data-dialog-drag-handle>
        <h2 className="ts-dialog-title" id="fortune-search-replace-title">
          {dialogsLocale(context).titles.findReplace}
        </h2>
        <button
          type="button"
          className="ts-dialog-close"
          aria-label={button.close}
          title={button.close}
          onClick={closeDialog}
        >
          <X size={16} strokeWidth={ICON_STROKE} aria-hidden />
        </button>
      </div>
      <div className="ts-dialog-body fortune-search-replace-body">
        <Tabs
          className="fortune-search-replace-tabs"
          aria-label={dialogsLocale(context).titles.findReplace}
          tabs={[
            { id: "find", label: findAndReplace.find },
            { id: "replace", label: findAndReplace.replace },
          ]}
          value={showReplace ? "replace" : "find"}
          onChange={(id) => setShowReplace(id === "replace")}
        />
        <div className="ctBox">
          <label className="field" htmlFor="fortune-find-what">
            <span>{findAndReplace.findTextbox}</span>
            <input
              id="fortune-find-what"
              ref={findInput}
              className="formulaInputFocus"
              type="text"
              // eslint-disable-next-line jsx-a11y/no-autofocus
              autoFocus
              spellCheck="false"
              title={findAndReplace.wildcardHint}
              onKeyDown={onInputKeyDown}
              value={searchText}
              onChange={(e) => {
                setSearchText(e.target.value);
                setStatus("");
              }}
            />
          </label>
          {showReplace && (
            <label className="field" htmlFor="fortune-replace-with">
              <span>{findAndReplace.replaceTextbox}</span>
              <input
                id="fortune-replace-with"
                className="formulaInputFocus"
                type="text"
                spellCheck="false"
                onKeyDown={onInputKeyDown}
                value={replaceText}
                onChange={(e) => setReplaceText(e.target.value)}
              />
            </label>
          )}
          {showOptions && (
            <div className="options">
              <div className="option-selects">
                <label className="field" htmlFor="fortune-find-within">
                  <span>{findAndReplace.within}</span>
                  <select
                    id="fortune-find-within"
                    value={options.scope}
                    onChange={(e) =>
                      setOption("scope", e.target.value as Options["scope"])
                    }
                  >
                    <option value="sheet">{findAndReplace.withinSheet}</option>
                    <option value="workbook">
                      {findAndReplace.withinWorkbook}
                    </option>
                  </select>
                </label>
                <label className="field" htmlFor="fortune-find-search">
                  <span>{findAndReplace.searchBy}</span>
                  <select
                    id="fortune-find-search"
                    value={options.searchBy}
                    onChange={(e) =>
                      setOption(
                        "searchBy",
                        e.target.value as Options["searchBy"]
                      )
                    }
                  >
                    <option value="rows">{findAndReplace.byRows}</option>
                    <option value="columns">{findAndReplace.byColumns}</option>
                  </select>
                </label>
                <label className="field" htmlFor="fortune-find-lookin">
                  <span>{findAndReplace.lookIn}</span>
                  <select
                    id="fortune-find-lookin"
                    value={effective.lookIn}
                    disabled={showReplace}
                    onChange={(e) =>
                      setOption("lookIn", e.target.value as Options["lookIn"])
                    }
                  >
                    <option value="formulas">
                      {findAndReplace.lookInFormulas}
                    </option>
                    <option value="values">
                      {findAndReplace.lookInValues}
                    </option>
                    <option value="notes">{findAndReplace.lookInNotes}</option>
                  </select>
                </label>
              </div>
              <div className="option-checks">
                <label htmlFor="fortune-find-case">
                  <input
                    id="fortune-find-case"
                    type="checkbox"
                    checked={options.matchCase}
                    onChange={(e) => setOption("matchCase", e.target.checked)}
                  />
                  {findAndReplace.matchCase}
                </label>
                <label htmlFor="fortune-find-entire">
                  <input
                    id="fortune-find-entire"
                    type="checkbox"
                    checked={options.matchEntire}
                    onChange={(e) => setOption("matchEntire", e.target.checked)}
                  />
                  {findAndReplace.matchEntire}
                </label>
                <div className="hint">{findAndReplace.wildcardHint}</div>
              </div>
            </div>
          )}
        </div>
        <div className="status" role="status" aria-live="polite">
          {status}
        </div>
        {results.length > 0 && (
          <div
            id="searchAllbox"
            role="table"
            aria-rowcount={results.length + 1}
          >
            <div className="boxTitle" role="row">
              <span role="columnheader">
                {findAndReplace.searchTargetSheet}
              </span>
              <span role="columnheader">{findAndReplace.searchTargetCell}</span>
              <span role="columnheader">
                {findAndReplace.searchTargetValue}
              </span>
              <span role="columnheader">
                {findAndReplace.searchTargetFormula}
              </span>
            </div>
            <SearchResults
              results={results}
              selected={selected}
              onSelect={onSelectResult}
            />
          </div>
        )}
      </div>
      <div className="ts-dialog-footer btnBox">
        <div className="ts-dialog-footer-start">
          <Button
            variant="ghost"
            className="options-toggle"
            aria-expanded={showOptions}
            onClick={() => setShowOptions((v) => !v)}
          >
            {findAndReplace.optionsBtn} {showOptions ? "«" : "»"}
          </Button>
        </div>
        {showReplace && (
          <>
            {actionButton("replaceAllBtn", findAndReplace.allReplaceBtn, () =>
              onReplaceAll()
            )}
            {actionButton("replaceBtn", findAndReplace.replaceBtn, () =>
              onReplace()
            )}
          </>
        )}
        {actionButton("searchAllBtn", findAndReplace.allFindBtn, () =>
          onFindAll()
        )}
        {actionButton("searchPrevBtn", findAndReplace.findPrevBtn, () =>
          onFindNext(true)
        )}
        {actionButton(
          "searchNextBtn",
          findAndReplace.findBtn,
          () => onFindNext(false),
          true
        )}
        {actionButton("searchCloseBtn", button.close, closeDialog)}
      </div>
    </div>
  );
};

export default SearchReplace;
