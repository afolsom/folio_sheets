import { cellKey } from './formulaEngine';
import { rangesOverlap } from './mergeUtils';
import { getPivotBounds } from './pivotTableUtils';
import type { CellAddress, CellCommentThread, CellData, NormalizedRange, SheetData } from './types';

export interface MoveRangeResult {
  ok: true;
  sheet: SheetData;
  dest: NormalizedRange;
}

export interface MoveRangeError {
  ok: false;
  reason: string;
}

function cloneCell(cell: CellData): CellData {
  return {
    raw: cell.raw,
    ...(cell.style
      ? {
          style: {
            ...cell.style,
            ...(cell.style.borders ? { borders: { ...cell.style.borders } } : {}),
          },
        }
      : {}),
    ...(cell.dropdownId ? { dropdownId: cell.dropdownId } : {}),
  };
}

/**
 * Pure helper that moves cell contents, formatting, dropdowns, and contained merged cells
 * from `src` to `destAnchor` within the same worksheet.
 *
 * - Supports overlapping source/destination ranges safely via snapshotting.
 * - Preserves formula strings verbatim (Excel/Sheets move semantics).
 * - Clears vacated source cells (content + formatting).
 * - Blocks dropping onto pivot tables or splitting merged cells.
 */
export function moveSheetRange(
  sheet: SheetData,
  src: NormalizedRange,
  destAnchor: CellAddress,
): MoveRangeResult | MoveRangeError {
  const height = src.maxRow - src.minRow + 1;
  const width = src.maxCol - src.minCol + 1;
  if (height <= 0 || width <= 0) {
    return { ok: false, reason: 'Invalid source range.' };
  }

  const maxAnchorRow = Math.max(0, sheet.rowCount - height);
  const maxAnchorCol = Math.max(0, sheet.colCount - width);
  const destMinRow = Math.max(0, Math.min(maxAnchorRow, destAnchor.row));
  const destMinCol = Math.max(0, Math.min(maxAnchorCol, destAnchor.col));
  const dest: NormalizedRange = {
    minRow: destMinRow,
    maxRow: destMinRow + height - 1,
    minCol: destMinCol,
    maxCol: destMinCol + width - 1,
  };

  if (dest.minRow === src.minRow && dest.minCol === src.minCol) {
    return { ok: true, sheet, dest };
  }

  const dRow = dest.minRow - src.minRow;
  const dCol = dest.minCol - src.minCol;

  // Guard against moving out of or dropping into pivot tables
  if (sheet.pivots && sheet.pivots.length > 0) {
    for (const p of sheet.pivots) {
      const pb = getPivotBounds(p);
      if (rangesOverlap(src, pb)) {
        return {
          ok: false,
          reason: `Move the entire pivot table "${p.name}" instead of individual cells.`,
        };
      }
      if (rangesOverlap(dest, pb)) {
        return {
          ok: false,
          reason: `Can't drop cells onto pivot table "${p.name}".`,
        };
      }
    }
  }

  // Validate merges: reject partial merges crossing the source boundary
  const existingMerges = sheet.merges ?? [];
  const movingMerges: NormalizedRange[] = [];
  const survivingMerges: NormalizedRange[] = [];

  for (const m of existingMerges) {
    const insideSrc =
      m.minRow >= src.minRow &&
      m.maxRow <= src.maxRow &&
      m.minCol >= src.minCol &&
      m.maxCol <= src.maxCol;
    if (insideSrc) {
      movingMerges.push({
        minRow: m.minRow + dRow,
        maxRow: m.maxRow + dRow,
        minCol: m.minCol + dCol,
        maxCol: m.maxCol + dCol,
      });
      continue;
    }
    if (rangesOverlap(m, src)) {
      return {
        ok: false,
        reason: 'Select the entire merged cell before moving it.',
      };
    }
    // Any existing merge overlapping the destination is cleared by the moved block
    if (!rangesOverlap(m, dest)) {
      survivingMerges.push(m);
    }
  }

  // 1) Snapshot all source cells before mutating
  const snapshot = new Map<string, CellData>();
  for (let r = src.minRow; r <= src.maxRow; r++) {
    for (let c = src.minCol; c <= src.maxCol; c++) {
      const k = cellKey(r, c);
      const cell = sheet.cells[k];
      if (cell) {
        snapshot.set(`${r - src.minRow}:${c - src.minCol}`, cloneCell(cell));
      }
    }
  }

  // 2) Clear both source and destination cells cleanly (removes vacated contents & formatting)
  const cells: Record<string, CellData> = { ...sheet.cells };
  for (let r = src.minRow; r <= src.maxRow; r++) {
    for (let c = src.minCol; c <= src.maxCol; c++) {
      delete cells[cellKey(r, c)];
    }
  }
  for (let r = dest.minRow; r <= dest.maxRow; r++) {
    for (let c = dest.minCol; c <= dest.maxCol; c++) {
      delete cells[cellKey(r, c)];
    }
  }

  // 3) Stamp snapshot into destination
  snapshot.forEach((cell, relKey) => {
    const [drStr, dcStr] = relKey.split(':');
    const dr = Number(drStr);
    const dc = Number(dcStr);
    cells[cellKey(dest.minRow + dr, dest.minCol + dc)] = cell;
  });

  // 4) Move any cell comments contained in the source range and clear overwritten destination comments
  let nextComments = sheet.comments;
  if (sheet.comments) {
    const commentSnapshot = new Map<string, CellCommentThread>();
    let touched = false;
    for (let r = src.minRow; r <= src.maxRow; r++) {
      for (let c = src.minCol; c <= src.maxCol; c++) {
        const k = cellKey(r, c);
        const thread = sheet.comments[k];
        if (thread) {
          commentSnapshot.set(`${r - src.minRow}:${c - src.minCol}`, thread);
          touched = true;
        }
      }
    }
    if (!touched) {
      for (let r = dest.minRow; r <= dest.maxRow; r++) {
        for (let c = dest.minCol; c <= dest.maxCol; c++) {
          if (sheet.comments[cellKey(r, c)]) {
            touched = true;
            break;
          }
        }
        if (touched) break;
      }
    }
    if (touched) {
      const updatedComments: Record<string, CellCommentThread> = { ...sheet.comments };
      for (let r = src.minRow; r <= src.maxRow; r++) {
        for (let c = src.minCol; c <= src.maxCol; c++) {
          delete updatedComments[cellKey(r, c)];
        }
      }
      for (let r = dest.minRow; r <= dest.maxRow; r++) {
        for (let c = dest.minCol; c <= dest.maxCol; c++) {
          delete updatedComments[cellKey(r, c)];
        }
      }
      commentSnapshot.forEach((thread, relKey) => {
        const [drStr, dcStr] = relKey.split(':');
        updatedComments[cellKey(dest.minRow + Number(drStr), dest.minCol + Number(dcStr))] = thread;
      });
      nextComments = Object.keys(updatedComments).length > 0 ? updatedComments : undefined;
    }
  }

  const nextMerges = [...survivingMerges, ...movingMerges];

  return {
    ok: true,
    dest,
    sheet: {
      ...sheet,
      cells,
      ...(sheet.comments !== undefined || nextComments !== undefined
        ? { comments: nextComments }
        : {}),
      ...(existingMerges.length > 0 || nextMerges.length > 0
        ? { merges: nextMerges.length > 0 ? nextMerges : undefined }
        : {}),
    },
  };
}
