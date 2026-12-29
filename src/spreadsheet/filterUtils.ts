import { cellKey, formatDisplayValue, isErrorValue } from './formulaEngine';
import type { CellCommentThread, CellData, EvalValue, SheetAutoFilter, SheetData } from './types';

export interface FilterOption {
  value: string;
  label: string;
  /** Count of rows matching all OTHER active column filters */
  count: number;
  /** Total count across the entire unfiltered range */
  totalCount: number;
}

export function getCellFilterValue(
  sheet: SheetData,
  evaluated: Record<string, EvalValue>,
  row: number,
  col: number,
): string {
  const k = cellKey(row, col);
  const val = evaluated[k] ?? null;
  const style = sheet.cells[k]?.style;
  return formatDisplayValue(val, style);
}

export function getActiveFilterColumnCount(autoFilter?: SheetAutoFilter): number {
  if (!autoFilter) return 0;
  return Object.keys(autoFilter.columns).length;
}

export function computeHiddenRows(
  sheet: SheetData,
  evaluated: Record<string, EvalValue>,
  autoFilter?: SheetAutoFilter,
): Set<number> {
  const hidden = new Set<number>();
  if (!autoFilter) return hidden;

  const entries = Object.entries(autoFilter.columns).map(([colStr, allowed]) => ({
    col: Number(colStr),
    allowedSet: new Set(allowed),
  }));
  if (entries.length === 0) return hidden;

  const { minRow, maxRow } = autoFilter.range;
  const endRow = Math.min(maxRow, sheet.rowCount - 1);

  for (let r = minRow + 1; r <= endRow; r++) {
    for (const { col, allowedSet } of entries) {
      const val = getCellFilterValue(sheet, evaluated, r, col);
      if (!allowedSet.has(val)) {
        hidden.add(r);
        break;
      }
    }
  }

  return hidden;
}

export function getFilterOptionsForColumn(
  sheet: SheetData,
  evaluated: Record<string, EvalValue>,
  autoFilter: SheetAutoFilter,
  targetCol: number,
): FilterOption[] {
  const { minRow, maxRow } = autoFilter.range;
  const endRow = Math.min(maxRow, sheet.rowCount - 1);

  // Build active filters for all OTHER columns to show accurate cascading counts
  const otherFilters = Object.entries(autoFilter.columns)
    .filter(([colStr]) => Number(colStr) !== targetCol)
    .map(([colStr, allowed]) => ({
      col: Number(colStr),
      allowedSet: new Set(allowed),
    }));

  const countMap = new Map<string, { count: number; totalCount: number }>();

  for (let r = minRow + 1; r <= endRow; r++) {
    const val = getCellFilterValue(sheet, evaluated, r, targetCol);
    let matchesOthers = true;
    for (const { col, allowedSet } of otherFilters) {
      if (!allowedSet.has(getCellFilterValue(sheet, evaluated, r, col))) {
        matchesOthers = false;
        break;
      }
    }

    const prev = countMap.get(val);
    if (prev) {
      prev.totalCount += 1;
      if (matchesOthers) prev.count += 1;
    } else {
      countMap.set(val, { count: matchesOthers ? 1 : 0, totalCount: 1 });
    }
  }

  const options: FilterOption[] = [];
  for (const [value, counts] of countMap.entries()) {
    options.push({
      value,
      label: value === '' ? '(Blanks)' : value,
      count: counts.count,
      totalCount: counts.totalCount,
    });
  }

  // Sort blanks last; otherwise numeric/natural case-insensitive order
  options.sort((a, b) => {
    if (a.value === '' && b.value !== '') return 1;
    if (b.value === '' && a.value !== '') return -1;
    const na = Number(a.value.replace(/[$,%\s]/g, ''));
    const nb = Number(b.value.replace(/[$,%\s]/g, ''));
    if (
      a.value !== '' &&
      b.value !== '' &&
      Number.isFinite(na) &&
      Number.isFinite(nb) &&
      /^-?[$€£]?\d[\d,.]*%?$/.test(a.value.trim()) &&
      /^-?[$€£]?\d[\d,.]*%?$/.test(b.value.trim())
    ) {
      return na - nb;
    }
    return a.value.localeCompare(b.value, undefined, { numeric: true, sensitivity: 'base' });
  });

  return options;
}

/**
 * Sorts ONLY the data rows inside an autoFilter range (keeping the header row pinned
 * and leaving cells outside the filtered range untouched).
 */
export function sortAutoFilterRange(
  sheet: SheetData,
  evaluated: Record<string, EvalValue>,
  autoFilter: SheetAutoFilter,
  sortCol: number,
  asc: boolean,
): SheetData {
  const { minRow, maxRow, minCol, maxCol } = autoFilter.range;
  const startDataRow = minRow + 1;
  const endDataRow = Math.min(maxRow, sheet.rowCount - 1);
  if (endDataRow <= startDataRow) return sheet;

  const snapshot: Array<{ origRow: number; val: EvalValue; rowMap: Record<number, CellData> }> = [];
  for (let r = startDataRow; r <= endDataRow; r++) {
    const rowMap: Record<number, CellData> = {};
    for (let c = minCol; c <= maxCol; c++) {
      const cell = sheet.cells[cellKey(r, c)];
      if (cell) rowMap[c] = cell;
    }
    snapshot.push({ origRow: r, val: evaluated[cellKey(r, sortCol)] ?? null, rowMap });
  }

  snapshot.sort((a, b) => {
    const av = a.val;
    const bv = b.val;
    const aBlank = av === null || av === undefined || av === '';
    const bBlank = bv === null || bv === undefined || bv === '';
    if (aBlank && bBlank) return 0;
    if (aBlank) return 1;
    if (bBlank) return -1;
    const aErr = isErrorValue(av);
    const bErr = isErrorValue(bv);
    if (aErr && bErr) return av.error.localeCompare(bv.error);
    if (aErr) return 1;
    if (bErr) return -1;
    if (typeof av === 'number' && typeof bv === 'number') {
      return asc ? av - bv : bv - av;
    }
    const cmp = String(av).localeCompare(String(bv), undefined, {
      numeric: true,
      sensitivity: 'base',
    });
    return asc ? cmp : -cmp;
  });

  const nextCells: Record<string, CellData> = { ...sheet.cells };
  for (let r = startDataRow; r <= endDataRow; r++) {
    for (let c = minCol; c <= maxCol; c++) {
      delete nextCells[cellKey(r, c)];
    }
  }
  const rowRemap = new Map<number, number>();
  snapshot.forEach((item, idx) => {
    const targetRow = startDataRow + idx;
    if (item.origRow !== targetRow) {
      rowRemap.set(item.origRow, targetRow);
    }
    for (const [colStr, data] of Object.entries(item.rowMap)) {
      nextCells[cellKey(targetRow, Number(colStr))] = data;
    }
  });

  let nextComments = sheet.comments;
  if (sheet.comments && rowRemap.size > 0) {
    const movedComments: Array<{ key: string; thread: CellCommentThread }> = [];
    const removedKeys: string[] = [];
    for (let r = startDataRow; r <= endDataRow; r++) {
      const targetRow = rowRemap.get(r);
      if (targetRow === undefined) continue;
      for (let c = minCol; c <= maxCol; c++) {
        const k = cellKey(r, c);
        const thread = sheet.comments[k];
        if (thread) {
          removedKeys.push(k);
          movedComments.push({ key: cellKey(targetRow, c), thread });
        }
      }
    }
    if (removedKeys.length > 0) {
      const updated: Record<string, CellCommentThread> = { ...sheet.comments };
      for (const k of removedKeys) delete updated[k];
      for (const { key, thread } of movedComments) updated[key] = thread;
      nextComments = updated;
    }
  }

  return {
    ...sheet,
    cells: nextCells,
    ...(sheet.comments !== undefined ? { comments: nextComments } : {}),
  };
}
