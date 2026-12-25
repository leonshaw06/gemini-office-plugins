import React, { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react';
import { X, ZoomIn, ZoomOut } from 'lucide-react';

interface ImagePreviewModalProps {
  src: string;
  name: string;
  onClose: () => void;
}

interface Size {
  width: number;
  height: number;
}

interface ViewState {
  zoom: number;
  panX: number;
  panY: number;
  isFit: boolean;
}

interface DragState {
  pointerId: number;
  startX: number;
  startY: number;
  startPanX: number;
  startPanY: number;
  moved: boolean;
  startedOnImage: boolean;
}

const VIEWPORT_PADDING = 16;
const PAN_MARGIN = 24;
const MIN_ZOOM_FLOOR = 0.05;
const MAX_ZOOM_CEIL = 10;
const BUTTON_ZOOM_FACTOR = 1.25;
const DRAG_THRESHOLD_PX = 4;

function computeFitScale(nat: Size, vp: Size): number {
  if (nat.width <= 0 || nat.height <= 0 || vp.width <= 0 || vp.height <= 0) {
    return 1;
  }
  const availW = Math.max(1, vp.width - VIEWPORT_PADDING * 2);
  const availH = Math.max(1, vp.height - VIEWPORT_PADDING * 2);
  return Math.max(MIN_ZOOM_FLOOR, Math.min(1, availW / nat.width, availH / nat.height));
}

function clampPan(
  panX: number,
  panY: number,
  zoom: number,
  nat: Size | null,
  vp: Size,
): { x: number; y: number } {
  if (!nat || nat.width <= 0 || nat.height <= 0 || vp.width <= 0 || vp.height <= 0) {
    return { x: 0, y: 0 };
  }
  const halfDisplayedW = (nat.width * zoom) / 2;
  const halfDisplayedH = (nat.height * zoom) / 2;
  const halfVpW = vp.width / 2;
  const halfVpH = vp.height / 2;
  const maxX = halfDisplayedW > halfVpW ? halfDisplayedW - halfVpW + PAN_MARGIN : 0;
  const maxY = halfDisplayedH > halfVpH ? halfDisplayedH - halfVpH + PAN_MARGIN : 0;
  return {
    x: Math.max(-maxX, Math.min(maxX, panX)),
    y: Math.max(-maxY, Math.min(maxY, panY)),
  };
}

export const ImagePreviewModal: React.FC<ImagePreviewModalProps> = ({
  src,
  name,
  onClose,
}) => {
  const viewportRef = useRef<HTMLDivElement | null>(null);
  const imgRef = useRef<HTMLImageElement | null>(null);
  const dragRef = useRef<DragState | null>(null);

  const [naturalSize, setNaturalSize] = useState<Size | null>(null);
  const [viewportSize, setViewportSize] = useState<Size>({ width: 0, height: 0 });
  const [view, setView] = useState<ViewState>({ zoom: 1, panX: 0, panY: 0, isFit: true });
  const [isDragging, setIsDragging] = useState(false);

  const naturalSizeRef = useRef<Size | null>(null);
  const viewportSizeRef = useRef<Size>({ width: 0, height: 0 });
  const viewRef = useRef<ViewState>(view);

  naturalSizeRef.current = naturalSize;
  viewportSizeRef.current = viewportSize;
  viewRef.current = view;

  const fitScale = naturalSize
    ? computeFitScale(naturalSize, viewportSize)
    : 1;
  const minZoom = Math.max(MIN_ZOOM_FLOOR, Math.min(0.25, fitScale * 0.5));
  const maxZoom = MAX_ZOOM_CEIL;

  const commitView = useCallback((next: ViewState) => {
    viewRef.current = next;
    setView(next);
  }, []);

  const resetToFit = useCallback(() => {
    const nat = naturalSizeRef.current;
    const vp = viewportSizeRef.current;
    const nextFit = nat ? computeFitScale(nat, vp) : 1;
    commitView({ zoom: nextFit, panX: 0, panY: 0, isFit: true });
  }, [commitView]);

  const zoomAtClientPoint = useCallback(
    (targetZoomRaw: number, clientX?: number, clientY?: number) => {
      const vpEl = viewportRef.current;
      const nat = naturalSizeRef.current;
      const vp = viewportSizeRef.current;
      if (!vpEl || !nat || vp.width <= 0 || vp.height <= 0) return;

      const cur = viewRef.current;
      const nextFit = computeFitScale(nat, vp);
      const localMin = Math.max(MIN_ZOOM_FLOOR, Math.min(0.25, nextFit * 0.5));
      const nextZoom = Math.max(localMin, Math.min(MAX_ZOOM_CEIL, targetZoomRaw));

      if (Math.abs(nextZoom - cur.zoom) < 1e-4) return;

      const rect = vpEl.getBoundingClientRect();
      const focalX =
        clientX !== undefined ? clientX - rect.left - rect.width / 2 : 0;
      const focalY =
        clientY !== undefined ? clientY - rect.top - rect.height / 2 : 0;

      const ratio = nextZoom / cur.zoom;
      const rawPanX = focalX - (focalX - cur.panX) * ratio;
      const rawPanY = focalY - (focalY - cur.panY) * ratio;
      const clamped = clampPan(rawPanX, rawPanY, nextZoom, nat, vp);

      commitView({
        zoom: nextZoom,
        panX: clamped.x,
        panY: clamped.y,
        isFit: false,
      });
    },
    [commitView],
  );

  // Reset image metrics when switching source
  useEffect(() => {
    setNaturalSize(null);
    commitView({ zoom: 1, panX: 0, panY: 0, isFit: true });
    const img = imgRef.current;
    if (img && img.complete && img.naturalWidth > 0 && img.naturalHeight > 0) {
      setNaturalSize({ width: img.naturalWidth, height: img.naturalHeight });
    }
  }, [src, commitView]);

  // Track viewport dimensions so fit scale & pan clamping stay accurate on resize
  useLayoutEffect(() => {
    const vpEl = viewportRef.current;
    if (!vpEl) return;

    const updateSize = () => {
      const rect = vpEl.getBoundingClientRect();
      const next = { width: rect.width, height: rect.height };
      viewportSizeRef.current = next;
      setViewportSize(next);

      const nat = naturalSizeRef.current;
      if (!nat) return;
      const cur = viewRef.current;
      if (cur.isFit) {
        const nextFit = computeFitScale(nat, next);
        commitView({ zoom: nextFit, panX: 0, panY: 0, isFit: true });
      } else {
        const clamped = clampPan(cur.panX, cur.panY, cur.zoom, nat, next);
        if (clamped.x !== cur.panX || clamped.y !== cur.panY) {
          commitView({ ...cur, panX: clamped.x, panY: clamped.y });
        }
      }
    };

    updateSize();
    const ro = new ResizeObserver(updateSize);
    ro.observe(vpEl);
    return () => ro.disconnect();
  }, [commitView]);

  // Fit immediately once image natural dimensions become available
  useEffect(() => {
    if (!naturalSize) return;
    if (viewportSize.width <= 0 || viewportSize.height <= 0) return;
    if (viewRef.current.isFit) {
      commitView({
        zoom: computeFitScale(naturalSize, viewportSize),
        panX: 0,
        panY: 0,
        isFit: true,
      });
    }
  }, [naturalSize, viewportSize, commitView]);

  // Non-passive wheel listener so preventDefault reliably suppresses scrolling
  useEffect(() => {
    const vpEl = viewportRef.current;
    if (!vpEl) return;

    const handleWheel = (e: WheelEvent) => {
      if (!naturalSizeRef.current) return;
      e.preventDefault();
      e.stopPropagation();

      const rawDelta =
        e.deltaMode === 1
          ? e.deltaY * 16
          : e.deltaMode === 2
            ? e.deltaY * 100
            : e.deltaY;
      if (rawDelta === 0) return;

      const clampedDelta = Math.max(-240, Math.min(240, rawDelta));
      const factor = Math.exp(-clampedDelta * 0.002);
      zoomAtClientPoint(viewRef.current.zoom * factor, e.clientX, e.clientY);
    };

    vpEl.addEventListener('wheel', handleWheel, { passive: false });
    return () => vpEl.removeEventListener('wheel', handleWheel);
  }, [zoomAtClientPoint]);

  // Keyboard shortcuts while preview modal is open
  useEffect(() => {
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        onClose();
      } else if (e.key === '+' || e.key === '=') {
        e.preventDefault();
        zoomAtClientPoint(viewRef.current.zoom * BUTTON_ZOOM_FACTOR);
      } else if (e.key === '-' || e.key === '_') {
        e.preventDefault();
        zoomAtClientPoint(viewRef.current.zoom / BUTTON_ZOOM_FACTOR);
      } else if (e.key === '0') {
        e.preventDefault();
        resetToFit();
      }
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [onClose, zoomAtClientPoint, resetToFit]);

  const handleImageLoad = (e: React.SyntheticEvent<HTMLImageElement>) => {
    const img = e.currentTarget;
    if (img.naturalWidth > 0 && img.naturalHeight > 0) {
      setNaturalSize({ width: img.naturalWidth, height: img.naturalHeight });
    }
  };

  const handlePointerDown = (e: React.PointerEvent<HTMLDivElement>) => {
    if (e.button !== 0 || !naturalSizeRef.current) return;
    e.preventDefault();
    e.currentTarget.setPointerCapture(e.pointerId);
    dragRef.current = {
      pointerId: e.pointerId,
      startX: e.clientX,
      startY: e.clientY,
      startPanX: viewRef.current.panX,
      startPanY: viewRef.current.panY,
      moved: false,
      startedOnImage: e.target === imgRef.current,
    };
    setIsDragging(true);
  };

  const handlePointerMove = (e: React.PointerEvent<HTMLDivElement>) => {
    const drag = dragRef.current;
    if (!drag || drag.pointerId !== e.pointerId) return;

    const dx = e.clientX - drag.startX;
    const dy = e.clientY - drag.startY;
    if (!drag.moved && Math.hypot(dx, dy) > DRAG_THRESHOLD_PX) {
      drag.moved = true;
    }
    if (!drag.moved) return;

    const cur = viewRef.current;
    const clamped = clampPan(
      drag.startPanX + dx,
      drag.startPanY + dy,
      cur.zoom,
      naturalSizeRef.current,
      viewportSizeRef.current,
    );
    commitView({ ...cur, panX: clamped.x, panY: clamped.y });
  };

  const finishDrag = (e: React.PointerEvent<HTMLDivElement>, allowClickToggle: boolean) => {
    const drag = dragRef.current;
    if (!drag || drag.pointerId !== e.pointerId) return;

    if (e.currentTarget.hasPointerCapture(e.pointerId)) {
      e.currentTarget.releasePointerCapture(e.pointerId);
    }
    dragRef.current = null;
    setIsDragging(false);

    if (allowClickToggle && !drag.moved && drag.startedOnImage) {
      const nat = naturalSizeRef.current;
      const vp = viewportSizeRef.current;
      if (!nat) return;
      const nextFit = computeFitScale(nat, vp);
      const cur = viewRef.current;
      const isAtFit =
        cur.isFit ||
        (Math.abs(cur.zoom - nextFit) < 0.005 &&
          Math.abs(cur.panX) < 1 &&
          Math.abs(cur.panY) < 1);
      if (isAtFit && nextFit < 0.99) {
        zoomAtClientPoint(1, e.clientX, e.clientY);
      } else if (!isAtFit) {
        resetToFit();
      }
    }
  };

  const isPannable = Boolean(
    naturalSize &&
      (naturalSize.width * view.zoom > viewportSize.width ||
        naturalSize.height * view.zoom > viewportSize.height),
  );
  const isAtFit =
    view.isFit ||
    (Math.abs(view.zoom - fitScale) < 0.005 &&
      Math.abs(view.panX) < 1 &&
      Math.abs(view.panY) < 1);
  const zoomPercent = Math.round(view.zoom * 100);
  const canZoomIn = Boolean(naturalSize && view.zoom < maxZoom - 1e-3);
  const canZoomOut = Boolean(naturalSize && view.zoom > minZoom + 1e-3);

  const cursorClass = isDragging
    ? 'cursor-grabbing'
    : isPannable
      ? 'cursor-grab'
      : fitScale < 0.99
        ? 'cursor-zoom-in'
        : 'cursor-default';

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label={`预览图片：${name}`}
      className="fixed inset-0 z-50 bg-slate-900/70 backdrop-blur-[1px] flex items-center justify-center p-3"
      onClick={onClose}
    >
      <div
        className="bg-white rounded-xl shadow-2xl border border-slate-300 w-full max-w-[96vw] h-[88vh] max-h-[92vh] flex flex-col overflow-hidden text-black"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="px-3 py-2 border-b border-slate-200 bg-slate-50 flex items-center justify-between gap-2 shrink-0">
          <span className="text-[13px] font-medium truncate">{name}</span>
          <div className="flex items-center gap-1 shrink-0">
            <button
              type="button"
              disabled={!canZoomOut}
              onClick={() => zoomAtClientPoint(viewRef.current.zoom / BUTTON_ZOOM_FACTOR)}
              title="缩小 (-)"
              aria-label="缩小"
              className="p-1 rounded hover:bg-slate-200 disabled:opacity-40 disabled:hover:bg-transparent text-black cursor-pointer disabled:cursor-default"
            >
              <ZoomOut className="w-3.5 h-3.5" />
            </button>
            <button
              type="button"
              onClick={resetToFit}
              title="适应窗口 (0)"
              className="min-w-[44px] px-1.5 py-1 rounded hover:bg-slate-200 text-[12px] tabular-nums text-black cursor-pointer"
            >
              {zoomPercent}%
            </button>
            <button
              type="button"
              disabled={!canZoomIn}
              onClick={() => zoomAtClientPoint(viewRef.current.zoom * BUTTON_ZOOM_FACTOR)}
              title="放大 (+)"
              aria-label="放大"
              className="p-1 rounded hover:bg-slate-200 disabled:opacity-40 disabled:hover:bg-transparent text-black cursor-pointer disabled:cursor-default"
            >
              <ZoomIn className="w-3.5 h-3.5" />
            </button>
            <button
              type="button"
              disabled={fitScale >= 0.99 && isAtFit}
              onClick={() => {
                if (isAtFit) {
                  commitView({ zoom: 1, panX: 0, panY: 0, isFit: false });
                } else {
                  resetToFit();
                }
              }}
              title={isAtFit ? '查看原尺寸' : '适应窗口 (0)'}
              className="px-2 py-1 rounded hover:bg-slate-200 disabled:opacity-40 disabled:hover:bg-transparent text-[12px] text-black cursor-pointer disabled:cursor-default"
            >
              {isAtFit ? '原尺寸' : '适应'}
            </button>
            <button
              type="button"
              onClick={onClose}
              title="关闭预览 (Esc)"
              aria-label="关闭预览"
              className="p-1 rounded hover:bg-slate-200 text-black cursor-pointer"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        <div
          ref={viewportRef}
          onPointerDown={handlePointerDown}
          onPointerMove={handlePointerMove}
          onPointerUp={(e) => finishDrag(e, true)}
          onPointerCancel={(e) => finishDrag(e, false)}
          className={`relative flex-1 min-h-0 overflow-hidden select-none touch-none ${cursorClass}`}
          style={{
            backgroundImage:
              'linear-gradient(45deg, #f1f5f9 25%, transparent 25%), linear-gradient(-45deg, #f1f5f9 25%, transparent 25%), linear-gradient(45deg, transparent 75%, #f1f5f9 75%), linear-gradient(-45deg, transparent 75%, #f1f5f9 75%)',
            backgroundSize: '14px 14px',
            backgroundPosition: '0 0, 0 7px, 7px -7px, -7px 0px',
          }}
        >
          <img
            ref={imgRef}
            src={src}
            alt={name}
            draggable={false}
            onLoad={handleImageLoad}
            title="滚轮缩放 · 左键拖拽平移 · 单击切换适应/原尺寸"
            className="rounded shadow-sm"
            style={
              naturalSize
                ? {
                    position: 'absolute',
                    left: '50%',
                    top: '50%',
                    width: naturalSize.width,
                    height: naturalSize.height,
                    maxWidth: 'none',
                    maxHeight: 'none',
                    transformOrigin: 'center center',
                    transform: `translate(calc(-50% + ${view.panX}px), calc(-50% + ${view.panY}px)) scale(${view.zoom})`,
                  }
                : {
                    position: 'absolute',
                    left: '50%',
                    top: '50%',
                    maxWidth: 'calc(100% - 32px)',
                    maxHeight: 'calc(100% - 32px)',
                    objectFit: 'contain',
                    transform: 'translate(-50%, -50%)',
                  }
            }
          />
          <div className="pointer-events-none absolute bottom-2 right-2 px-2 py-0.5 rounded-full bg-white/85 border border-slate-200/90 text-[11px] text-slate-600 shadow-2xs">
            滚轮缩放 · 左键拖动平移
          </div>
        </div>
      </div>
    </div>
  );
};
