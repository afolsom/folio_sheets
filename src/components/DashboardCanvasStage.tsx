import {
  BarChart3,
  Gauge,
  Grid3x3,
  LayoutGrid,
  Move,
  Plus,
  TableProperties,
  Type,
} from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  CANVAS_CELL_H,
  CANVAS_CELL_W,
  CANVAS_GAP,
  CANVAS_MIN_H,
  CANVAS_MIN_W,
  CANVAS_PAD,
  CANVAS_STEP_X,
  CANVAS_STEP_Y,
  computeCanvasBounds,
  pixelsToGridCell,
  placementToPixels,
} from '../spreadsheet/dashboardCanvas';
import type { DashboardCanvasPlacement, DashboardWidgetRef } from '../spreadsheet/types';

export interface CanvasDragHandleProps {
  onPointerDown: (e: React.PointerEvent<HTMLElement>) => void;
}

export interface CanvasCardRenderCtx {
  slotIdx: number;
  slotRef: DashboardWidgetRef;
  placement: DashboardCanvasPlacement;
  isDragging: boolean;
  isResizing: boolean;
  isOverlapping: boolean;
  dragHandleProps: CanvasDragHandleProps;
  onBringForward: () => void;
  onSendBack: () => void;
}

export interface DashboardCanvasStageProps {
  insightId: string;
  insightName: string;
  slots: (DashboardWidgetRef | null)[];
  placements: Record<string, DashboardCanvasPlacement>;
  presenting: boolean;
  hasDataSheets: boolean;
  hasLibraryItems: boolean;
  dragWidgetMime: string;
  isCardLocked?: (slotRef: DashboardWidgetRef) => boolean;
  onCommitPlacement: (slotIdx: number, next: DashboardCanvasPlacement) => void;
  onBringForward: (slotIdx: number) => void;
  onSendBack: (slotIdx: number) => void;
  onDropLibraryWidget: (ref: DashboardWidgetRef, x: number, y: number) => void;
  onQuickCreate: (kind: 'chart' | 'pivot' | 'kpi' | 'cell-range' | 'text-box') => void;
  onCardClick?: (slotIdx: number, slotRef: DashboardWidgetRef) => void;
  renderCard: (ctx: CanvasCardRenderCtx) => React.ReactNode;
}

type InteractionState = {
  mode: 'move' | 'resize-se' | 'resize-e' | 'resize-s';
  slotIdx: number;
  pointerId: number;
  startClientX: number;
  startClientY: number;
  startPlacement: DashboardCanvasPlacement;
  startScale: number;
  draft: DashboardCanvasPlacement;
};

function rectsOverlap(
  a: { x: number; y: number; w: number; h: number },
  b: { x: number; y: number; w: number; h: number },
): boolean {
  return a.x < b.x + b.w && a.x + a.w > b.x && a.y < b.y + b.h && a.y + a.h > b.y;
}

export const DashboardCanvasStage: React.FC<DashboardCanvasStageProps> = ({
  insightId,
  insightName,
  slots,
  placements,
  presenting,
  hasDataSheets,
  hasLibraryItems,
  dragWidgetMime,
  isCardLocked,
  onCommitPlacement,
  onBringForward,
  onSendBack,
  onDropLibraryWidget,
  onQuickCreate,
  onCardClick,
  renderCard,
}) => {
  const viewportRef = useRef<HTMLDivElement>(null);
  const stageRef = useRef<HTMLDivElement>(null);
  const [viewportSize, setViewportSize] = useState<{ w: number; h: number }>({
    w: 1200,
    h: 700,
  });
  const [interaction, setInteraction] = useState<InteractionState | null>(null);
  const interactionRef = useRef<InteractionState | null>(null);
  interactionRef.current = interaction;
  const onCommitPlacementRef = useRef(onCommitPlacement);
  onCommitPlacementRef.current = onCommitPlacement;
  const isInteracting = interaction !== null;

  const [dropPreview, setDropPreview] = useState<{
    x: number;
    y: number;
    w: number;
    h: number;
  } | null>(null);

  useEffect(() => {
    const el = viewportRef.current;
    if (!el) return;
    const measure = () => {
      const rect = el.getBoundingClientRect();
      if (rect.width > 0 && rect.height > 0) {
        setViewportSize({ w: rect.width, h: rect.height });
      }
    };
    measure();
    const ro = new ResizeObserver(measure);
    ro.observe(el);
    return () => ro.disconnect();
  }, []);

  const activeItems = useMemo(() => {
    const list: Array<{
      slotIdx: number;
      slotRef: DashboardWidgetRef;
      placement: DashboardCanvasPlacement;
    }> = [];
    for (let i = 0; i < slots.length; i++) {
      const ref = slots[i];
      if (!ref) continue;
      const p = placements[String(i)];
      if (!p) continue;
      list.push({ slotIdx: i, slotRef: ref, placement: p });
    }
    return list;
  }, [slots, placements]);

  const effectivePlacements = useMemo(() => {
    if (!interaction) return placements;
    return {
      ...placements,
      [String(interaction.slotIdx)]: interaction.draft,
    };
  }, [placements, interaction]);

  const bounds = useMemo(
    () =>
      computeCanvasBounds(
        slots,
        effectivePlacements,
        interaction?.draft ?? dropPreview ?? null,
      ),
    [slots, effectivePlacements, interaction, dropPreview],
  );

  // Compute uniform auto-fit scale so ALL objects stay completely visible inside the viewport
  const padX = presenting ? 36 : 24;
  const padY = presenting ? 28 : 20;
  const availW = Math.max(120, viewportSize.w - padX);
  const availH = Math.max(120, viewportSize.h - padY);
  const rawScale = Math.min(availW / bounds.stageW, availH / bounds.stageH);
  const scale = Math.max(0.18, Math.min(presenting ? 1.5 : 1.25, rawScale));
  const scaleRef = useRef(scale);
  scaleRef.current = scale;

  // Determine which cards overlap another card (to show quiet layer buttons cleanly)
  const overlappingSet = useMemo(() => {
    const set = new Set<number>();
    if (activeItems.length <= 1) return set;
    for (let i = 0; i < activeItems.length; i++) {
      const a = effectivePlacements[String(activeItems[i].slotIdx)] ?? activeItems[i].placement;
      for (let j = i + 1; j < activeItems.length; j++) {
        const b = effectivePlacements[String(activeItems[j].slotIdx)] ?? activeItems[j].placement;
        if (rectsOverlap(a, b)) {
          set.add(activeItems[i].slotIdx);
          set.add(activeItems[j].slotIdx);
        }
      }
    }
    return set;
  }, [activeItems, effectivePlacements]);

  useEffect(() => {
    if (!isInteracting) return;
    const onMove = (e: PointerEvent) => {
      const cur = interactionRef.current;
      if (!cur || e.pointerId !== cur.pointerId) return;
      const dxPx = (e.clientX - cur.startClientX) / cur.startScale;
      const dyPx = (e.clientY - cur.startClientY) / cur.startScale;
      const dCol = Math.round(dxPx / CANVAS_STEP_X);
      const dRow = Math.round(dyPx / CANVAS_STEP_Y);
      const sp = cur.startPlacement;

      let next: DashboardCanvasPlacement;
      if (cur.mode === 'move') {
        next = {
          ...sp,
          x: Math.max(0, sp.x + dCol),
          y: Math.max(0, sp.y + dRow),
        };
      } else if (cur.mode === 'resize-e') {
        next = {
          ...sp,
          w: Math.max(CANVAS_MIN_W, sp.w + dCol),
        };
      } else if (cur.mode === 'resize-s') {
        next = {
          ...sp,
          h: Math.max(CANVAS_MIN_H, sp.h + dRow),
        };
      } else {
        next = {
          ...sp,
          w: Math.max(CANVAS_MIN_W, sp.w + dCol),
          h: Math.max(CANVAS_MIN_H, sp.h + dRow),
        };
      }

      setInteraction((prev) => {
        if (!prev) return null;
        if (
          prev.draft.x === next.x &&
          prev.draft.y === next.y &&
          prev.draft.w === next.w &&
          prev.draft.h === next.h
        ) {
          return prev;
        }
        return { ...prev, draft: next };
      });
    };

    const finish = (e: PointerEvent) => {
      const cur = interactionRef.current;
      if (!cur || e.pointerId !== cur.pointerId) return;
      setInteraction(null);
      const changed =
        cur.draft.x !== cur.startPlacement.x ||
        cur.draft.y !== cur.startPlacement.y ||
        cur.draft.w !== cur.startPlacement.w ||
        cur.draft.h !== cur.startPlacement.h;
      if (changed) {
        onCommitPlacementRef.current(cur.slotIdx, cur.draft);
      }
    };

    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', finish);
    window.addEventListener('pointercancel', finish);
    return () => {
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', finish);
      window.removeEventListener('pointercancel', finish);
    };
  }, [isInteracting]);

  const startInteraction = (
    e: React.PointerEvent<HTMLElement>,
    mode: InteractionState['mode'],
    slotIdx: number,
    placement: DashboardCanvasPlacement,
  ) => {
    if (presenting || e.button !== 0) return;
    // Ignore pointer starts on buttons inside card headers
    const target = e.target as HTMLElement | null;
    if (mode === 'move' && target?.closest('button, input, textarea, select, [role="button"]')) {
      return;
    }
    e.stopPropagation();
    e.preventDefault();
    try {
      e.currentTarget.setPointerCapture(e.pointerId);
    } catch {
      // Ignore capture errors on synthetic pointers
    }
    setInteraction({
      mode,
      slotIdx,
      pointerId: e.pointerId,
      startClientX: e.clientX,
      startClientY: e.clientY,
      startPlacement: placement,
      startScale: scaleRef.current,
      draft: placement,
    });
  };

  const clientToGrid = (clientX: number, clientY: number) => {
    const rect = stageRef.current?.getBoundingClientRect();
    if (!rect) return { x: 0, y: 0 };
    const lx = (clientX - rect.left) / scaleRef.current;
    const ly = (clientY - rect.top) / scaleRef.current;
    return pixelsToGridCell(lx, ly);
  };

  const handleStageDragOver = (e: React.DragEvent) => {
    if (presenting || !Array.from(e.dataTransfer.types).includes(dragWidgetMime)) return;
    e.preventDefault();
    e.dataTransfer.dropEffect = 'copy';
    const cell = clientToGrid(e.clientX, e.clientY);
    const w = 10;
    const h = 7;
    if (
      !dropPreview ||
      dropPreview.x !== cell.x ||
      dropPreview.y !== cell.y
    ) {
      setDropPreview({ x: cell.x, y: cell.y, w, h });
    }
  };

  const handleStageDrop = (e: React.DragEvent) => {
    if (presenting) return;
    const raw = e.dataTransfer.getData(dragWidgetMime);
    setDropPreview(null);
    if (!raw) return;
    e.preventDefault();
    try {
      const ref = JSON.parse(raw) as DashboardWidgetRef;
      if (
        ref &&
        typeof ref === 'object' &&
        (ref.kind === 'chart' ||
          ref.kind === 'pivot' ||
          ref.kind === 'inline-chart' ||
          ref.kind === 'inline-pivot' ||
          ref.kind === 'text-box' ||
          ref.kind === 'cell-range' ||
          ref.kind === 'kpi')
      ) {
        const cell = clientToGrid(e.clientX, e.clientY);
        onDropLibraryWidget(ref, cell.x, cell.y);
      }
    } catch {
      // Ignore invalid drag payload
    }
  };

  const showGridOverlay = !presenting && (interaction !== null || dropPreview !== null);
  const scaledW = Math.round(bounds.stageW * scale);
  const scaledH = Math.round(bounds.stageH * scale);
  const highestActiveZ = useMemo(() => {
    let m = 1;
    for (const item of activeItems) {
      const z = effectivePlacements[String(item.slotIdx)]?.zIndex ?? item.placement.zIndex;
      if (z > m) m = z;
    }
    return m;
  }, [activeItems, effectivePlacements]);

  const draftPx = interaction ? placementToPixels(interaction.draft) : null;
  const dropPx = dropPreview ? placementToPixels(dropPreview) : null;

  return (
    <div
      ref={viewportRef}
      className="relative flex flex-1 min-h-0 min-w-0 items-center justify-center overflow-hidden bg-slate-100/80 dark:bg-[#0b1220]"
      onDragOver={handleStageDragOver}
      onDragLeave={(e) => {
        if (!e.currentTarget.contains(e.relatedTarget as Node | null)) {
          setDropPreview(null);
        }
      }}
      onDrop={handleStageDrop}
    >
      {/* Scaled Logical Stage Wrapper */}
      <div
        style={{
          width: `${scaledW}px`,
          height: `${scaledH}px`,
        }}
        className="relative shrink-0"
      >
        <div
          ref={stageRef}
          style={{
            width: `${bounds.stageW}px`,
            height: `${bounds.stageH}px`,
            transform: `scale(${scale})`,
            transformOrigin: 'top left',
          }}
          className={`relative rounded-xl border ${
            presenting
              ? 'border-transparent bg-transparent'
              : 'border-slate-200 bg-white/85 dark:border-slate-800 dark:bg-[#0f172a]/80 shadow-xs'
          }`}
        >
          {/* Subtle Snap Grid Guide (only visible while dragging or resizing) */}
          {showGridOverlay && (
            <div
              aria-hidden="true"
              className="pointer-events-none absolute inset-0 rounded-xl"
              style={{
                padding: `${CANVAS_PAD}px`,
              }}
            >
              <div
                className="h-full w-full"
                style={{
                  backgroundImage: `linear-gradient(to right, rgba(13, 110, 82, 0.14) 1px, transparent 1px), linear-gradient(to bottom, rgba(13, 110, 82, 0.14) 1px, transparent 1px)`,
                  backgroundSize: `${CANVAS_STEP_X}px ${CANVAS_STEP_Y}px`,
                  backgroundPosition: '0 0',
                }}
              />
              {/* Subtle cell size ticks */}
              <div
                className="absolute rounded border border-dashed border-[#0D6E52]/25 pointer-events-none"
                style={{
                  left: `${CANVAS_PAD}px`,
                  top: `${CANVAS_PAD}px`,
                  width: `${bounds.cols * CANVAS_CELL_W + (bounds.cols - 1) * CANVAS_GAP}px`,
                  height: `${bounds.rows * CANVAS_CELL_H + (bounds.rows - 1) * CANVAS_GAP}px`,
                }}
              />
            </div>
          )}

          {/* Empty Canvas Onboarding Prompt */}
          {activeItems.length === 0 && !dropPreview && (
            <div className="absolute inset-0 flex flex-col items-center justify-center p-10 text-center">
              <LayoutGrid className="h-10 w-10 text-slate-300 dark:text-slate-600 mb-3" />
              <p className="text-lg font-semibold text-slate-800 dark:text-slate-100">
                {presenting ? insightName : 'Flexible Canvas'}
              </p>
              <p className="mt-1 text-sm text-slate-500 dark:text-slate-400 max-w-md">
                {presenting
                  ? 'This canvas page has no cards yet.'
                  : hasLibraryItems
                    ? 'Add as many charts, pivots, KPIs, ranges, or text boxes as you like—or drag items in from the library. Everything snaps to the grid and scales to fit your screen.'
                    : 'Add as many charts, pivots, KPIs, ranges, or text boxes as you like. Move, overlap, and resize freely—the entire page always scales to fit.'}
              </p>
              {!presenting && (
                <div className="mt-5 flex flex-wrap items-center justify-center gap-2">
                  <button
                    type="button"
                    disabled={!hasDataSheets}
                    onClick={() => onQuickCreate('chart')}
                    className="inline-flex items-center gap-1.5 rounded-lg bg-[#0D6E52] px-3.5 py-2 text-xs font-semibold text-white hover:bg-[#0A5842] disabled:opacity-45 cursor-pointer"
                  >
                    <BarChart3 className="h-3.5 w-3.5" />
                    New chart
                  </button>
                  <button
                    type="button"
                    disabled={!hasDataSheets}
                    onClick={() => onQuickCreate('pivot')}
                    className="inline-flex items-center gap-1.5 rounded-lg border border-[#0D6E52] bg-[#ECFDF5] px-3.5 py-2 text-xs font-semibold text-[#065F46] hover:bg-[#D1FAE5] disabled:opacity-45 cursor-pointer"
                  >
                    <TableProperties className="h-3.5 w-3.5" />
                    New pivot
                  </button>
                  <button
                    type="button"
                    disabled={!hasDataSheets}
                    onClick={() => onQuickCreate('kpi')}
                    className="inline-flex items-center gap-1.5 rounded-lg border border-[#0D6E52] bg-white px-3.5 py-2 text-xs font-semibold text-[#065F46] hover:bg-[#ECFDF5] disabled:opacity-45 cursor-pointer"
                  >
                    <Gauge className="h-3.5 w-3.5" />
                    KPI card
                  </button>
                  <button
                    type="button"
                    disabled={!hasDataSheets}
                    onClick={() => onQuickCreate('cell-range')}
                    className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-xs font-semibold text-slate-700 hover:border-[#0D6E52] hover:text-[#065F46] disabled:opacity-45 cursor-pointer"
                  >
                    <Grid3x3 className="h-3.5 w-3.5" />
                    Cell range
                  </button>
                  <button
                    type="button"
                    onClick={() => onQuickCreate('text-box')}
                    className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-xs font-semibold text-slate-700 hover:border-[#0D6E52] hover:text-[#065F46] cursor-pointer"
                  >
                    <Type className="h-3.5 w-3.5" />
                    Text box
                  </button>
                </div>
              )}
            </div>
          )}

          {/* Snap Preview Box for Active Drag / Resize */}
          {!presenting && draftPx && (
            <div
              aria-hidden="true"
              style={{
                left: `${draftPx.left}px`,
                top: `${draftPx.top}px`,
                width: `${draftPx.width}px`,
                height: `${draftPx.height}px`,
                zIndex: highestActiveZ + 5,
              }}
              className="pointer-events-none absolute rounded-xl border-2 border-dashed border-[#0D6E52] bg-[#0D6E52]/10"
            />
          )}

          {/* Snap Preview Box for Library Drag-Over */}
          {!presenting && dropPx && (
            <div
              aria-hidden="true"
              style={{
                left: `${dropPx.left}px`,
                top: `${dropPx.top}px`,
                width: `${dropPx.width}px`,
                height: `${dropPx.height}px`,
                zIndex: highestActiveZ + 6,
              }}
              className="pointer-events-none absolute flex items-center justify-center rounded-xl border-2 border-dashed border-[#0D6E52] bg-[#ECFDF5]/80 dark:bg-emerald-950/60"
            >
              <div className="inline-flex items-center gap-1.5 text-sm font-semibold text-[#065F46] dark:text-emerald-300">
                <Plus className="h-4 w-4" />
                Drop to place
              </div>
            </div>
          )}

          {/* Placed Dashboard Cards */}
          {activeItems.map(({ slotIdx, slotRef, placement }) => {
            const isInteractingThis = interaction?.slotIdx === slotIdx;
            const isDraggingThis = isInteractingThis && interaction.mode === 'move';
            const isResizingThis = isInteractingThis && interaction.mode !== 'move';
            const displayPlacement = isInteractingThis ? interaction.draft : placement;
            const px = placementToPixels(displayPlacement);
            const locked = Boolean(isCardLocked?.(slotRef));
            const isOverlapping = overlappingSet.has(slotIdx);

            return (
              <div
                key={`${insightId}:canvas:${slotIdx}`}
                onClick={() => onCardClick?.(slotIdx, slotRef)}
                style={{
                  left: `${px.left}px`,
                  top: `${px.top}px`,
                  width: `${px.width}px`,
                  height: `${px.height}px`,
                  zIndex: isInteractingThis ? highestActiveZ + 10 : placement.zIndex,
                }}
                className={`group/card absolute flex flex-col ${
                  isInteractingThis ? 'select-none shadow-2xl' : isOverlapping ? 'shadow-md' : ''
                }`}
              >
                <div className="flex flex-1 min-h-0 min-w-0 flex-col">
                  {renderCard({
                    slotIdx,
                    slotRef,
                    placement: displayPlacement,
                    isDragging: isDraggingThis,
                    isResizing: isResizingThis,
                    isOverlapping,
                    dragHandleProps: {
                      onPointerDown: (e) => {
                        if (locked) return;
                        startInteraction(e, 'move', slotIdx, placement);
                      },
                    },
                    onBringForward: () => onBringForward(slotIdx),
                    onSendBack: () => onSendBack(slotIdx),
                  })}
                </div>

                {/* Resize Handles (right edge, bottom edge, bottom-right corner) */}
                {!presenting && !locked && (
                  <>
                    <div
                      role="separator"
                      aria-orientation="vertical"
                      aria-label="Resize card width"
                      onPointerDown={(e) => startInteraction(e, 'resize-e', slotIdx, placement)}
                      className="absolute top-3 bottom-3 -right-1.5 w-3 cursor-ew-resize z-20"
                    />
                    <div
                      role="separator"
                      aria-orientation="horizontal"
                      aria-label="Resize card height"
                      onPointerDown={(e) => startInteraction(e, 'resize-s', slotIdx, placement)}
                      className="absolute left-3 right-3 -bottom-1.5 h-3 cursor-ns-resize z-20"
                    />
                    <button
                      type="button"
                      aria-label="Resize card"
                      title="Drag to resize"
                      onPointerDown={(e) => startInteraction(e, 'resize-se', slotIdx, placement)}
                      className={`absolute -bottom-1 -right-1 z-30 flex h-5 w-5 items-center justify-center rounded-md border border-slate-300 bg-white text-slate-400 shadow-xs cursor-nwse-resize transition-opacity hover:border-[#0D6E52] hover:text-[#0D6E52] dark:border-slate-600 dark:bg-slate-800 dark:text-slate-300 ${
                        isResizingThis
                          ? 'opacity-100 border-[#0D6E52] text-[#0D6E52]'
                          : 'opacity-0 group-hover/card:opacity-100 focus-visible:opacity-100'
                      }`}
                    >
                      <svg
                        viewBox="0 0 12 12"
                        className="h-3 w-3"
                        fill="none"
                        stroke="currentColor"
                        strokeWidth="1.6"
                        strokeLinecap="round"
                        aria-hidden="true"
                      >
                        <path d="M10 4L4 10" />
                        <path d="M10 8L8 10" />
                      </svg>
                    </button>
                  </>
                )}
              </div>
            );
          })}
        </div>
      </div>

      {/* Subtle Fit Readout (edit mode only when cards exist) */}
      {!presenting && activeItems.length > 0 && (
        <div
          aria-live="polite"
          className="pointer-events-none absolute bottom-2 right-3 flex items-center gap-2 text-[11px] font-medium text-slate-500 dark:text-slate-400 tabular-nums"
        >
          {interaction ? (
            <span className="inline-flex items-center gap-1 rounded-md border border-[#0D6E52]/30 bg-white/95 px-2 py-0.5 text-[#065F46] shadow-xs dark:bg-[#0f172a]/95 dark:text-emerald-300">
              <Move className="h-3 w-3" />
              {interaction.draft.w}×{interaction.draft.h}
            </span>
          ) : (
            <span>
              {activeItems.length} {activeItems.length === 1 ? 'card' : 'cards'} · Fit{' '}
              {Math.round(scale * 100)}%
            </span>
          )}
        </div>
      )}
    </div>
  );
};
