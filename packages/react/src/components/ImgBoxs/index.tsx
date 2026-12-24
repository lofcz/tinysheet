import _ from "lodash";
import { onImageMoveStart, onImageResizeStart } from "@lofcz/tinysheet-core";
import React, { useContext, useMemo } from "react";
import WorkbookContext from "../../context";

const ImgBoxs: React.FC = () => {
  const { context, setContext, refs } = useContext(WorkbookContext);
  const activeImg = useMemo(() => {
    return _.find(context.insertedImgs, { id: context.activeImg });
  }, [context.activeImg, context.insertedImgs]);
  // right-click: select the picture and open its menu (Place in Cell, ...)
  const openImageMenu = (e: React.MouseEvent, id: string) => {
    if (context.allowEdit === false) return;
    e.preventDefault();
    e.stopPropagation();
    const wb = refs.workbookContainer.current?.getBoundingClientRect();
    if (!wb) return;
    setContext((ctx) => {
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

  return (
    <div id="luckysheet-image-showBoxs">
      {activeImg && (
        <div
          id="luckysheet-modal-dialog-activeImage"
          className="luckysheet-modal-dialog"
          style={{
            padding: 0,
            position: "absolute",
            zIndex: 300,
            width: activeImg.width * context.zoomRatio,
            height: activeImg.height * context.zoomRatio,
            left: activeImg.left * context.zoomRatio,
            top: activeImg.top * context.zoomRatio,
          }}
        >
          <div
            className="luckysheet-modal-dialog-border"
            style={{ position: "absolute" }}
          />
          <div
            className="luckysheet-modal-dialog-content"
            style={{
              width: activeImg.width * context.zoomRatio,
              height: activeImg.height * context.zoomRatio,
              backgroundImage: `url("${activeImg.src.replace(
                /["\\\r\n]/g,
                encodeURIComponent
              )}")`,
              backgroundSize: `${activeImg.width * context.zoomRatio}px ${
                activeImg.height * context.zoomRatio
              }px`,
              backgroundRepeat: "no-repeat",
              // context.activeImg.width * context.zoomRatio +
              // context.activeImg.height * context.zoomRatio,
            }}
            onMouseDown={(e) => {
              e.stopPropagation();
              if (e.button !== 0) return;
              // no text selection or native image drag while moving it
              e.preventDefault();
              const { nativeEvent } = e;
              setContext((ctx) => {
                onImageMoveStart(ctx, refs.globalCache, nativeEvent);
              });
            }}
            onContextMenu={(e) => openImageMenu(e, activeImg.id)}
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
      )}
      <div className="img-list">
        {context.insertedImgs?.map((v: any) => {
          const { id, left, top, width, height, src } = v;
          if (v.id === context.activeImg) return null;
          return (
            <div
              id={id}
              key={id}
              className="luckysheet-modal-dialog luckysheet-modal-dialog-image"
              style={{
                width: width * context.zoomRatio,
                height: height * context.zoomRatio,
                padding: 0,
                position: "absolute",
                left: left * context.zoomRatio,
                top: top * context.zoomRatio,
                zIndex: 200,
              }}
              onMouseDown={(e) => {
                e.stopPropagation();
                if (e.button !== 0) return;
                // one gesture selects the picture and moves it (Excel)
                e.preventDefault();
                const { nativeEvent } = e;
                setContext((ctx) => {
                  onImageMoveStart(ctx, refs.globalCache, nativeEvent, id);
                });
              }}
              onContextMenu={(e) => openImageMenu(e, id)}
              onClick={(e) => {
                setContext((ctx) => {
                  ctx.activeImg = id;
                });
                e.stopPropagation();
              }}
              tabIndex={0}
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
                  alt=""
                  style={{
                    width: width * context.zoomRatio,
                    height: height * context.zoomRatio,
                  }}
                />
              </div>
              <div className="luckysheet-modal-dialog-border" />
            </div>
          );
        })}
      </div>
      <div className="cell-date-picker" />
    </div>
  );
};

export default ImgBoxs;
