import _ from "lodash";
import {
  commitOpenEdit,
  ensureImageAnchors,
  getImageBox,
  isComposingKey,
  isImageAnchored,
  israngeseleciton,
  nudgeActiveImage,
  onImageMoveStart,
  onImageResizeStart,
  removeActiveImage,
} from "@lofcz/tinysheet-core";
import type { Context, Image } from "@lofcz/tinysheet-core";
import React, { useContext, useEffect, useMemo } from "react";
import WorkbookContext from "../../context";
import { activateOnKey } from "../SheetOverlay/activateOnKey";

/** Beyond the end of any sheet (px). */
const FAR = 1e7;

type Freeze = NonNullable<
  ReturnType<Context["getRefs"]>["globalCache"]["freezen"]
>[string];

type Span = {
  key: string;
  /** how far its pictures move to stay with the frozen cells (px) */
  offset: number;
  /** the pictures' px that show: under the frozen cells nothing does */
  from: number;
  to: number;
  /** whether a picture starting at this px belongs here */
  owns: (start: number) => boolean;
};

/** One axis of the sheet: its frozen rows (columns), if any, and the rest. */
function spans(data: any[] | undefined, scroll: number): Span[] {
  if (!data) {
    return [{ key: "all", offset: 0, from: -FAR, to: FAR, owns: () => true }];
  }
  const [edge, , start] = data as number[];
  const offset = scroll - start;
  return [
    {
      key: "scrolled",
      offset: 0,
      from: edge + offset,
      to: FAR,
      owns: (at) => at >= edge,
    },
    { key: "frozen", offset, from: -FAR, to: edge, owns: (at) => at < edge },
  ];
}

/**
 * The panes of the sheet. Pictures over frozen rows and columns stay put like
 * the cells under them; the others scroll under these (Excel).
 */
function sheetPanes(ctx: Context, freeze: Freeze | undefined) {
  const rows = spans(freeze?.horizontal?.freezenhorizontaldata, ctx.scrollTop);
  const columns = spans(freeze?.vertical?.freezenverticaldata, ctx.scrollLeft);
  return rows.flatMap((row) => columns.map((column) => ({ row, column })));
}

const ImgBoxs: React.FC = () => {
  const { context, setContext, refs } = useContext(WorkbookContext);
  const activeImg = useMemo(() => {
    return _.find(context.insertedImgs, { id: context.activeImg });
  }, [context.activeImg, context.insertedImgs]);
  // a selected picture that is gone (undone, deleted by another editor, on
  // another sheet) is selected no more
  const selectionGone = context.activeImg != null && !activeImg;
  useEffect(() => {
    if (!selectionGone) return;
    setContext(
      (ctx) => {
        if (!_.some(ctx.insertedImgs, { id: ctx.activeImg })) {
          ctx.activeImg = undefined;
        }
      },
      { noHistory: true }
    );
  }, [selectionGone, setContext]);

  /**
   * Runs `action` with the cell's edit entered, as when a cell is clicked;
   * not while a formula waits for a reference.
   */
  const withoutEdit = (action: (ctx: Context) => void) => {
    setContext((ctx) => {
      if (ctx.luckysheetCellUpdate.length > 0 && israngeseleciton(ctx)) return;
      commitOpenEdit(ctx);
      action(ctx);
    });
    refs.cellInput.current?.focus({ preventScroll: true });
  };
  // right-click: select the picture and open its menu (Place in Cell, ...)
  const openImageMenu = (e: React.MouseEvent, id: string) => {
    if (context.allowEdit === false) return;
    e.preventDefault();
    e.stopPropagation();
    const wb = refs.workbookContainer.current?.getBoundingClientRect();
    if (!wb) return;
    withoutEdit((ctx) => {
      ctx.activeImg = id;
      ctx.contextMenu = {
        x: e.clientX - wb.left,
        y: e.clientY - wb.top,
        pageX: e.pageX,
        pageY: e.pageY,
        imageMenu: true,
      };
    });
  };

  // The grid keeps the focus while a picture is selected; the keys are for
  // the picture (Excel).
  const takesKeys =
    !!activeImg &&
    context.luckysheetCellUpdate.length === 0 &&
    _.isEmpty(context.contextMenu);
  useEffect(() => {
    const container = refs.workbookContainer.current;
    if (!takesKeys || !container) return undefined;
    const onKeyDown = (e: KeyboardEvent) => {
      const target = e.target as HTMLElement;
      if (
        target !== refs.cellInput.current &&
        !target.classList.contains("fortune-sheet-overlay")
      ) {
        return;
      }
      if (isComposingKey(e) || e.metaKey) return;
      // typing edits no cell while a picture is selected (AltGr is Ctrl+Alt)
      if (
        e.ctrlKey === e.altKey &&
        (e.key.length === 1 || ["F2", "Enter", "Tab"].includes(e.key))
      ) {
        e.preventDefault();
        e.stopPropagation();
        return;
      }
      if (e.ctrlKey || e.altKey) return;
      const step = e.shiftKey ? 10 : 1;
      const arrows: Record<string, [number, number]> = {
        ArrowLeft: [-step, 0],
        ArrowRight: [step, 0],
        ArrowUp: [0, -step],
        ArrowDown: [0, step],
      };
      const move = arrows[e.key];
      let action: (ctx: Context) => void;
      if (move) action = (ctx) => nudgeActiveImage(ctx, move[0], move[1]);
      else if (e.key === "Delete" || e.key === "Backspace") {
        action = removeActiveImage;
      } else if (e.key === "Escape") {
        action = (ctx) => {
          ctx.activeImg = undefined;
        };
      } else return;
      e.preventDefault();
      e.stopPropagation();
      setContext(action);
    };
    container.addEventListener("keydown", onKeyDown, true);
    return () => container.removeEventListener("keydown", onKeyDown, true);
  }, [takesKeys, refs.cellInput, refs.workbookContainer, setContext]);

  const zoom = context.zoomRatio;
  const boxOf = (img: Image) => {
    const box = getImageBox(context, context.currentSheetId, img);
    return {
      left: box.left * zoom,
      top: box.top * zoom,
      width: box.width * zoom,
      height: box.height * zoom,
    };
  };

  // Pictures of older files have no cell anchor yet: they get one where they
  // are (not an undo step), as charts do.
  const { currentSheetId, insertedImgs } = context;
  useEffect(() => {
    if ((insertedImgs ?? []).every(isImageAnchored)) return;
    setContext((ctx) => ensureImageAnchors(ctx, currentSheetId), {
      noHistory: true,
    });
  }, [currentSheetId, insertedImgs, setContext]);

  const renderActive = (img: Image) => {
    const box = boxOf(img);
    return (
      <div
        key={img.id}
        id="luckysheet-modal-dialog-activeImage"
        className="luckysheet-modal-dialog"
        style={{ ...box, padding: 0, position: "absolute", zIndex: 300 }}
      >
        <div
          className="luckysheet-modal-dialog-border"
          style={{ position: "absolute" }}
        />
        <div
          className="luckysheet-modal-dialog-content"
          style={{
            width: box.width,
            height: box.height,
            backgroundImage: `url("${img.src.replace(
              /["\\\r\n]/g,
              encodeURIComponent
            )}")`,
            backgroundSize: `${box.width}px ${box.height}px`,
            backgroundRepeat: "no-repeat",
          }}
          onMouseDown={(e) => {
            e.stopPropagation();
            if (e.button !== 0) return;
            // no text selection or native image drag while moving it
            e.preventDefault();
            const { nativeEvent } = e;
            withoutEdit((ctx) => {
              onImageMoveStart(ctx, refs.globalCache, nativeEvent);
            });
          }}
          onContextMenu={(e) => openImageMenu(e, img.id)}
        />
        <div className="luckysheet-modal-dialog-resize">
          {["lt", "mt", "lm", "rm", "rt", "lb", "mb", "rb"].map((v) => (
            <div
              key={v}
              className={`luckysheet-modal-dialog-resize-item luckysheet-modal-dialog-resize-item-${v}`}
              data-type={v}
              onMouseDown={(e) => {
                e.stopPropagation();
                if (e.button !== 0) return;
                e.preventDefault();
                const { nativeEvent } = e;
                setContext((ctx) => {
                  onImageResizeStart(ctx, refs.globalCache, nativeEvent, v);
                });
              }}
            />
          ))}
        </div>
      </div>
    );
  };

  /** `own`: in the pane the picture belongs to; others show what reaches in. */
  const renderPicture = (img: Image, own: boolean) => {
    const { id, src } = img;
    const box = boxOf(img);
    const select = () =>
      withoutEdit((ctx) => {
        ctx.activeImg = id;
      });
    return (
      <div
        id={own ? id : undefined}
        key={id}
        className="luckysheet-modal-dialog luckysheet-modal-dialog-image"
        style={{ ...box, padding: 0, position: "absolute", zIndex: 200 }}
        onMouseDown={(e) => {
          e.stopPropagation();
          if (e.button !== 0) return;
          // one gesture selects the picture and moves it (Excel)
          e.preventDefault();
          const { nativeEvent } = e;
          withoutEdit((ctx) => {
            onImageMoveStart(ctx, refs.globalCache, nativeEvent, id);
          });
        }}
        onContextMenu={(e) => openImageMenu(e, id)}
        onClick={(e) => {
          select();
          e.stopPropagation();
        }}
        onKeyDown={activateOnKey(select)}
        tabIndex={own ? 0 : -1}
      >
        <div
          className="luckysheet-modal-dialog-content"
          style={{
            width: "100%",
            height: "100%",
            overflow: "hidden",
            position: "relative",
          }}
        >
          <img
            src={src}
            alt={(img as { alt?: string }).alt ?? ""}
            style={{ width: box.width, height: box.height }}
          />
        </div>
        <div className="luckysheet-modal-dialog-border" />
      </div>
    );
  };

  const images = context.insertedImgs ?? [];
  const panes = sheetPanes(
    context,
    refs.globalCache.freezen?.[context.currentSheetId]
  );
  return (
    <div id="luckysheet-image-showBoxs">
      {images.length > 0 &&
        panes.map(({ row, column }) => (
          <div
            key={`${row.key}-${column.key}`}
            className="img-list"
            style={
              panes.length === 1
                ? undefined
                : {
                    position: "absolute",
                    left: column.offset,
                    top: row.offset,
                    width: 0,
                    height: 0,
                    zIndex: 200,
                    // of an empty box: the insets reach out of it
                    clipPath: `inset(${row.from}px ${-column.to}px ${-row.to}px ${column.from}px)`,
                  }
            }
          >
            {images.map((img) => {
              const { left, top, width, height } = boxOf(img);
              const own = row.owns(top) && column.owns(left);
              if (own && img.id === context.activeImg) return renderActive(img);
              const reaches =
                (row.owns(top) || (top < row.to && top + height > row.from)) &&
                (column.owns(left) ||
                  (left < column.to && left + width > column.from));
              return own || reaches ? renderPicture(img, own) : null;
            })}
          </div>
        ))}
      <div className="cell-date-picker" />
    </div>
  );
};

export default ImgBoxs;
