import type {
  DashboardCanvasPlacement,
  DashboardLayoutMode,
  DashboardWidgetRef,
} from './types';

export const CANVAS_BASE_COLS = 24;
export const CANVAS_BASE_ROWS = 14;
export const CANVAS_CELL_W = 46;
export const CANVAS_CELL_H = 44;
export const CANVAS_GAP = 10;
export const CANVAS_PAD = 14;
export const CANVAS_MIN_W = 2;
export const CANVAS_MIN_H = 2;

export const CANVAS_STEP_X = CANVAS_CELL_W + CANVAS_GAP;
export const CANVAS_STEP_Y = CANVAS_CELL_H + CANVAS_GAP;

export function defaultCanvasSizeForKind(kind: DashboardWidgetRef['kind']): {
  w: number;
  h: number;
} {
  switch (kind) {
    case 'kpi':
      return { w: 6, h: 4 };
    case 'text-box':
      return { w: 8, h: 5 };
    case 'chart':
    case 'inline-chart':
      return { w: 10, h: 7 };
    case 'pivot':
    case 'inline-pivot':
    case 'cell-range':
      return { w: 12, h: 7 };
  }
}

export function sanitizePlacement(
  raw: Partial<DashboardCanvasPlacement> | undefined,
  fallbackZ = 1,
): DashboardCanvasPlacement | null {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return null;
  const x = Number.isFinite(raw.x) ? Math.max(0, Math.round(raw.x as number)) : 0;
  const y = Number.isFinite(raw.y) ? Math.max(0, Math.round(raw.y as number)) : 0;
  const w = Number.isFinite(raw.w)
    ? Math.max(CANVAS_MIN_W, Math.round(raw.w as number))
    : 8;
  const h = Number.isFinite(raw.h)
    ? Math.max(CANVAS_MIN_H, Math.round(raw.h as number))
    : 6;
  const zIndex = Number.isFinite(raw.zIndex)
    ? Math.max(1, Math.round(raw.zIndex as number))
    : fallbackZ;
  return { x, y, w, h, zIndex };
}

export function nextMaxZIndex(
  placements: Record<string, DashboardCanvasPlacement> | undefined,
): number {
  let maxZ = 0;
  if (placements) {
    for (const p of Object.values(placements)) {
      if (p && Number.isFinite(p.zIndex) && p.zIndex > maxZ) {
        maxZ = p.zIndex;
      }
    }
  }
  return maxZ + 1;
}

export function fixedSlotToCanvasPlacement(
  fromLayout: DashboardLayoutMode,
  slotIdx: number,
  zIndex = slotIdx + 1,
): DashboardCanvasPlacement {
  if (fromLayout === '2-vertical') {
    if (slotIdx === 0) return { x: 0, y: 0, w: 12, h: 14, zIndex };
    if (slotIdx === 1) return { x: 12, y: 0, w: 12, h: 14, zIndex };
  } else if (fromLayout === '2-horizontal') {
    if (slotIdx === 0) return { x: 0, y: 0, w: 24, h: 7, zIndex };
    if (slotIdx === 1) return { x: 0, y: 7, w: 24, h: 7, zIndex };
  } else if (fromLayout === '2x2') {
    if (slotIdx === 0) return { x: 0, y: 0, w: 12, h: 7, zIndex };
    if (slotIdx === 1) return { x: 12, y: 0, w: 12, h: 7, zIndex };
    if (slotIdx === 2) return { x: 0, y: 7, w: 12, h: 7, zIndex };
    if (slotIdx === 3) return { x: 12, y: 7, w: 12, h: 7, zIndex };
  }
  // Extra widgets beyond the fixed 2/4 slots stack cleanly in rows below the base area
  const extraIdx = Math.max(0, slotIdx - (fromLayout === '2x2' ? 4 : 2));
  const col = (extraIdx % 2) * 12;
  const row = CANVAS_BASE_ROWS + Math.floor(extraIdx / 2) * 7;
  return { x: col, y: row, w: 12, h: 7, zIndex };
}

function rectsOverlap(
  a: { x: number; y: number; w: number; h: number },
  b: { x: number; y: number; w: number; h: number },
): boolean {
  return a.x < b.x + b.w && a.x + a.w > b.x && a.y < b.y + b.h && a.y + a.h > b.y;
}

export function findOpenCanvasPlacement(
  slots: (DashboardWidgetRef | null)[],
  placements: Record<string, DashboardCanvasPlacement>,
  w: number,
  h: number,
): DashboardCanvasPlacement {
  const safeW = Math.max(CANVAS_MIN_W, Math.round(w));
  const safeH = Math.max(CANVAS_MIN_H, Math.round(h));
  const occupied: DashboardCanvasPlacement[] = [];
  let maxBottom = 0;

  for (let i = 0; i < slots.length; i++) {
    if (!slots[i]) continue;
    const p = placements[String(i)];
    if (!p) continue;
    occupied.push(p);
    maxBottom = Math.max(maxBottom, p.y + p.h);
  }

  const maxSearchRows = Math.max(CANVAS_BASE_ROWS - safeH, maxBottom + safeH);
  for (let y = 0; y <= maxSearchRows; y++) {
    for (let x = 0; x <= CANVAS_BASE_COLS - safeW; x++) {
      const candidate = { x, y, w: safeW, h: safeH };
      if (!occupied.some((occ) => rectsOverlap(candidate, occ))) {
        return { ...candidate, zIndex: nextMaxZIndex(placements) };
      }
    }
  }

  return {
    x: 0,
    y: maxBottom,
    w: safeW,
    h: safeH,
    zIndex: nextMaxZIndex(placements),
  };
}

export function ensureCanvasPlacements(
  slots: (DashboardWidgetRef | null)[],
  existing: Record<string, DashboardCanvasPlacement> | undefined,
  fromLayout: DashboardLayoutMode,
): Record<string, DashboardCanvasPlacement> {
  const next: Record<string, DashboardCanvasPlacement> = {};

  // First pass: copy valid existing placements for currently populated slots
  if (existing) {
    for (let i = 0; i < slots.length; i++) {
      if (!slots[i]) continue;
      const clean = sanitizePlacement(existing[String(i)], i + 1);
      if (clean) {
        next[String(i)] = clean;
      }
    }
  }

  // Second pass: assign deterministic placements for any populated slot lacking one
  for (let i = 0; i < slots.length; i++) {
    const ref = slots[i];
    if (!ref) continue;
    const key = String(i);
    if (next[key]) continue;

    if (fromLayout !== 'canvas') {
      const fallback = fixedSlotToCanvasPlacement(fromLayout, i, nextMaxZIndex(next));
      next[key] = fallback;
    } else {
      const { w, h } = defaultCanvasSizeForKind(ref.kind);
      next[key] = findOpenCanvasPlacement(slots, next, w, h);
    }
  }

  return next;
}

export function cloneCanvasPlacements(
  placements: Record<string, DashboardCanvasPlacement> | undefined,
): Record<string, DashboardCanvasPlacement> | undefined {
  if (!placements || typeof placements !== 'object' || Array.isArray(placements)) {
    return undefined;
  }
  const out: Record<string, DashboardCanvasPlacement> = {};
  for (const [k, v] of Object.entries(placements)) {
    if (!/^\d+$/.test(k)) continue;
    const clean = sanitizePlacement(v);
    if (clean) out[k] = clean;
  }
  return Object.keys(out).length > 0 ? out : undefined;
}

export function compactCanvasZIndices(
  placements: Record<string, DashboardCanvasPlacement>,
): Record<string, DashboardCanvasPlacement> {
  const entries = Object.entries(placements).sort(
    (a, b) => a[1].zIndex - b[1].zIndex || Number(a[0]) - Number(b[0]),
  );
  const out: Record<string, DashboardCanvasPlacement> = {};
  entries.forEach(([key, val], idx) => {
    out[key] = { ...val, zIndex: idx + 1 };
  });
  return out;
}

export interface CanvasBounds {
  cols: number;
  rows: number;
  stageW: number;
  stageH: number;
}

export function computeCanvasBounds(
  slots: (DashboardWidgetRef | null)[],
  placements: Record<string, DashboardCanvasPlacement>,
  extraRect?: { x: number; y: number; w: number; h: number } | null,
): CanvasBounds {
  let maxCol = CANVAS_BASE_COLS;
  let maxRow = CANVAS_BASE_ROWS;

  for (let i = 0; i < slots.length; i++) {
    if (!slots[i]) continue;
    const p = placements[String(i)];
    if (!p) continue;
    if (p.x + p.w > maxCol) maxCol = p.x + p.w;
    if (p.y + p.h > maxRow) maxRow = p.y + p.h;
  }

  if (extraRect) {
    if (extraRect.x + extraRect.w > maxCol) maxCol = extraRect.x + extraRect.w;
    if (extraRect.y + extraRect.h > maxRow) maxRow = extraRect.y + extraRect.h;
  }

  return {
    cols: maxCol,
    rows: maxRow,
    stageW: CANVAS_PAD * 2 + maxCol * CANVAS_CELL_W + (maxCol - 1) * CANVAS_GAP,
    stageH: CANVAS_PAD * 2 + maxRow * CANVAS_CELL_H + (maxRow - 1) * CANVAS_GAP,
  };
}

export function placementToPixels(p: {
  x: number;
  y: number;
  w: number;
  h: number;
}): { left: number; top: number; width: number; height: number } {
  return {
    left: CANVAS_PAD + p.x * CANVAS_STEP_X,
    top: CANVAS_PAD + p.y * CANVAS_STEP_Y,
    width: p.w * CANVAS_CELL_W + (p.w - 1) * CANVAS_GAP,
    height: p.h * CANVAS_CELL_H + (p.h - 1) * CANVAS_GAP,
  };
}

export function pixelsToGridCell(logicalX: number, logicalY: number): {
  x: number;
  y: number;
} {
  return {
    x: Math.max(0, Math.round((logicalX - CANVAS_PAD) / CANVAS_STEP_X)),
    y: Math.max(0, Math.round((logicalY - CANVAS_PAD) / CANVAS_STEP_Y)),
  };
}
