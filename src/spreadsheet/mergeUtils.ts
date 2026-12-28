import { cellKey } from './formulaEngine';
import type { NormalizedRange } from './types';

export interface MergeLookup {
  /** Top-left anchor cell key ("r,c") -> merge range */
  anchors: Map<string, NormalizedRange>;
  /** Non-anchor covered cell key ("r,c") -> merge range */
  covered: Map<string, NormalizedRange>;
}

export function isValidMergeRange(r: NormalizedRange): boolean {
  return (
    Number.isInteger(r.minRow) &&
    Number.isInteger(r.maxRow) &&
    Number.isInteger(r.minCol) &&
    Number.isInteger(r.maxCol) &&
    r.minRow >= 0 &&
    r.minCol >= 0 &&
    r.maxRow >= r.minRow &&
    r.maxCol >= r.minCol &&
    (r.maxRow > r.minRow || r.maxCol > r.minCol)
  );
}

export function rangesOverlap(a: NormalizedRange, b: NormalizedRange): boolean {
  return !(
    a.maxRow < b.minRow ||
    a.minRow > b.maxRow ||
    a.maxCol < b.minCol ||
    a.minCol > b.maxCol
  );
}

export function sanitizeMerges(raw: unknown): NormalizedRange[] {
  if (!Array.isArray(raw)) return [];
  const accepted: NormalizedRange[] = [];
  for (const item of raw) {
    if (!item || typeof item !== 'object') continue;
    const candidate = item as Partial<NormalizedRange>;
    if (
      typeof candidate.minRow !== 'number' ||
      typeof candidate.maxRow !== 'number' ||
      typeof candidate.minCol !== 'number' ||
      typeof candidate.maxCol !== 'number'
    ) {
      continue;
    }
    const normalized: NormalizedRange = {
      minRow: Math.min(candidate.minRow, candidate.maxRow),
      maxRow: Math.max(candidate.minRow, candidate.maxRow),
      minCol: Math.min(candidate.minCol, candidate.maxCol),
      maxCol: Math.max(candidate.minCol, candidate.maxCol),
    };
    if (!isValidMergeRange(normalized)) continue;
    if (accepted.some((m) => rangesOverlap(m, normalized))) continue;
    accepted.push(normalized);
  }
  return accepted;
}

export function buildMergeLookup(merges?: NormalizedRange[]): MergeLookup {
  const anchors = new Map<string, NormalizedRange>();
  const covered = new Map<string, NormalizedRange>();
  if (!merges || merges.length === 0) return { anchors, covered };

  for (const m of merges) {
    if (!isValidMergeRange(m)) continue;
    anchors.set(cellKey(m.minRow, m.minCol), m);
    for (let r = m.minRow; r <= m.maxRow; r++) {
      for (let c = m.minCol; c <= m.maxCol; c++) {
        if (r === m.minRow && c === m.minCol) continue;
        covered.set(cellKey(r, c), m);
      }
    }
  }
  return { anchors, covered };
}

export function findMergeAt(
  merges: NormalizedRange[] | undefined,
  row: number,
  col: number,
): NormalizedRange | undefined {
  if (!merges || merges.length === 0) return undefined;
  return merges.find(
    (m) => row >= m.minRow && row <= m.maxRow && col >= m.minCol && col <= m.maxCol,
  );
}

export function findOverlappingMerges(
  merges: NormalizedRange[] | undefined,
  range: NormalizedRange,
): NormalizedRange[] {
  if (!merges || merges.length === 0) return [];
  return merges.filter((m) => rangesOverlap(m, range));
}

export function expandRangeForMerges(
  range: NormalizedRange,
  merges: NormalizedRange[] | undefined,
): NormalizedRange {
  if (!merges || merges.length === 0) return range;
  let { minRow, maxRow, minCol, maxCol } = range;
  let changed = true;
  while (changed) {
    changed = false;
    for (const m of merges) {
      if (rangesOverlap({ minRow, maxRow, minCol, maxCol }, m)) {
        if (m.minRow < minRow) {
          minRow = m.minRow;
          changed = true;
        }
        if (m.maxRow > maxRow) {
          maxRow = m.maxRow;
          changed = true;
        }
        if (m.minCol < minCol) {
          minCol = m.minCol;
          changed = true;
        }
        if (m.maxCol > maxCol) {
          maxCol = m.maxCol;
          changed = true;
        }
      }
    }
  }
  return { minRow, maxRow, minCol, maxCol };
}

export function shiftMergesOnInsertRow(
  merges: NormalizedRange[] | undefined,
  insertAt: number,
  count = 1,
): NormalizedRange[] | undefined {
  const n = Math.max(0, Math.floor(count));
  if (!merges || merges.length === 0 || n === 0) return merges;
  return merges.map((m) => ({
    ...m,
    minRow: insertAt <= m.minRow ? m.minRow + n : m.minRow,
    maxRow: insertAt <= m.maxRow ? m.maxRow + n : m.maxRow,
  }));
}

export function shiftMergesOnDeleteRow(
  merges: NormalizedRange[] | undefined,
  delAt: number,
): NormalizedRange[] | undefined {
  if (!merges || merges.length === 0) return merges;
  const next: NormalizedRange[] = [];
  for (const m of merges) {
    const minRow = delAt < m.minRow ? m.minRow - 1 : m.minRow;
    const maxRow = delAt <= m.maxRow ? m.maxRow - 1 : m.maxRow;
    const updated = { ...m, minRow, maxRow };
    if (isValidMergeRange(updated)) {
      next.push(updated);
    }
  }
  return next.length > 0 ? next : undefined;
}

export function shiftMergesOnInsertCol(
  merges: NormalizedRange[] | undefined,
  insertAt: number,
  count = 1,
): NormalizedRange[] | undefined {
  const n = Math.max(0, Math.floor(count));
  if (!merges || merges.length === 0 || n === 0) return merges;
  return merges.map((m) => ({
    ...m,
    minCol: insertAt <= m.minCol ? m.minCol + n : m.minCol,
    maxCol: insertAt <= m.maxCol ? m.maxCol + n : m.maxCol,
  }));
}

export function shiftMergesOnDeleteCol(
  merges: NormalizedRange[] | undefined,
  delAt: number,
): NormalizedRange[] | undefined {
  if (!merges || merges.length === 0) return merges;
  const next: NormalizedRange[] = [];
  for (const m of merges) {
    const minCol = delAt < m.minCol ? m.minCol - 1 : m.minCol;
    const maxCol = delAt <= m.maxCol ? m.maxCol - 1 : m.maxCol;
    const updated = { ...m, minCol, maxCol };
    if (isValidMergeRange(updated)) {
      next.push(updated);
    }
  }
  return next.length > 0 ? next : undefined;
}
