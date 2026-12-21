import { cellKey, parseCellRef } from './formulaEngine';
import type { CellAddress, EvalValue, NormalizedRange, SheetData } from './types';

export function isCellPopulated(
  sheet: SheetData,
  evaluated: Record<string, EvalValue>,
  row: number,
  col: number,
): boolean {
  const k = cellKey(row, col);
  const raw = sheet.cells[k]?.raw;
  if (raw !== undefined && raw.trim() !== '') return true;
  const val = evaluated[k];
  return val !== null && val !== undefined && val !== '';
}

/**
 * Matches Excel / Google Sheets Ctrl+Arrow / Ctrl+Shift+Arrow data-edge jumping:
 * - If current cell AND next cell in direction are populated, stops at the last
 *   consecutive populated cell before an empty cell (or sheet edge).
 * - Otherwise, skips empty cells and stops at the first populated cell (or sheet edge).
 */
export function findDataEdge(
  sheet: SheetData,
  evaluated: Record<string, EvalValue>,
  fromRow: number,
  fromCol: number,
  dRow: -1 | 0 | 1,
  dCol: -1 | 0 | 1,
): CellAddress {
  const maxR = sheet.rowCount - 1;
  const maxC = sheet.colCount - 1;
  const inBounds = (r: number, c: number) => r >= 0 && r <= maxR && c >= 0 && c <= maxC;

  let nr = fromRow + dRow;
  let nc = fromCol + dCol;
  if (!inBounds(nr, nc)) return { row: fromRow, col: fromCol };

  const startFilled = isCellPopulated(sheet, evaluated, fromRow, fromCol);
  const nextFilled = isCellPopulated(sheet, evaluated, nr, nc);

  if (startFilled && nextFilled) {
    let lastR = nr;
    let lastC = nc;
    while (true) {
      const candR = lastR + dRow;
      const candC = lastC + dCol;
      if (!inBounds(candR, candC)) break;
      if (!isCellPopulated(sheet, evaluated, candR, candC)) break;
      lastR = candR;
      lastC = candC;
    }
    return { row: lastR, col: lastC };
  }

  // Starting on empty cell or stepping off the edge of a data block: jump to next populated cell
  while (inBounds(nr, nc)) {
    if (isCellPopulated(sheet, evaluated, nr, nc)) {
      return { row: nr, col: nc };
    }
    nr += dRow;
    nc += dCol;
  }

  // Hit sheet boundary with no more populated cells in this direction
  return {
    row: dRow === 1 ? maxR : dRow === -1 ? 0 : fromRow,
    col: dCol === 1 ? maxC : dCol === -1 ? 0 : fromCol,
  };
}

/**
 * Finds the contiguous rectangular region around (row, col) for smart Ctrl+A selection.
 * Expands the bounding box while any cell adjacent (within 1 row/col) to the box is populated.
 */
export function findCurrentRegion(
  sheet: SheetData,
  evaluated: Record<string, EvalValue>,
  row: number,
  col: number,
): NormalizedRange {
  const maxR = sheet.rowCount - 1;
  const maxC = sheet.colCount - 1;

  // First check whether the active cell or any 8-neighbor is populated
  let seedRow = -1;
  let seedCol = -1;
  for (let r = Math.max(0, row - 1); r <= Math.min(maxR, row + 1); r++) {
    for (let c = Math.max(0, col - 1); c <= Math.min(maxC, col + 1); c++) {
      if (isCellPopulated(sheet, evaluated, r, c)) {
        seedRow = r;
        seedCol = c;
        break;
      }
    }
    if (seedRow !== -1) break;
  }

  if (seedRow === -1) {
    return { minRow: 0, maxRow: maxR, minCol: 0, maxCol: maxC };
  }

  let minRow = seedRow;
  let maxRow = seedRow;
  let minCol = seedCol;
  let maxCol = seedCol;

  let expanded = true;
  while (expanded) {
    expanded = false;
    if (minRow > 0) {
      const r = minRow - 1;
      for (let c = Math.max(0, minCol - 1); c <= Math.min(maxC, maxCol + 1); c++) {
        if (isCellPopulated(sheet, evaluated, r, c)) {
          minRow = r;
          minCol = Math.min(minCol, c);
          maxCol = Math.max(maxCol, c);
          expanded = true;
          break;
        }
      }
    }
    if (maxRow < maxR) {
      const r = maxRow + 1;
      for (let c = Math.max(0, minCol - 1); c <= Math.min(maxC, maxCol + 1); c++) {
        if (isCellPopulated(sheet, evaluated, r, c)) {
          maxRow = r;
          minCol = Math.min(minCol, c);
          maxCol = Math.max(maxCol, c);
          expanded = true;
          break;
        }
      }
    }
    if (minCol > 0) {
      const c = minCol - 1;
      for (let r = Math.max(0, minRow - 1); r <= Math.min(maxR, maxRow + 1); r++) {
        if (isCellPopulated(sheet, evaluated, r, c)) {
          minCol = c;
          minRow = Math.min(minRow, r);
          maxRow = Math.max(maxRow, r);
          expanded = true;
          break;
        }
      }
    }
    if (maxCol < maxC) {
      const c = maxCol + 1;
      for (let r = Math.max(0, minRow - 1); r <= Math.min(maxR, maxRow + 1); r++) {
        if (isCellPopulated(sheet, evaluated, r, c)) {
          maxCol = c;
          minRow = Math.min(minRow, r);
          maxRow = Math.max(maxRow, r);
          expanded = true;
          break;
        }
      }
    }
  }

  return { minRow, maxRow, minCol, maxCol };
}

/**
 * Returns the bottom-right populated cell (including spilled dynamic array outputs).
 */
export function getPopulatedBounds(
  sheet: SheetData,
  evaluated: Record<string, EvalValue>,
): { maxRow: number; maxCol: number } {
  let maxRow = 0;
  let maxCol = 0;

  const touch = (key: string) => {
    const ref = parseCellRef(key);
    if (!ref) return;
    if (ref.row < sheet.rowCount && ref.col < sheet.colCount) {
      if (ref.row > maxRow) maxRow = ref.row;
      if (ref.col > maxCol) maxCol = ref.col;
    }
  };

  for (const [k, cell] of Object.entries(sheet.cells)) {
    if (cell && cell.raw.trim() !== '') touch(k);
  }
  for (const [k, val] of Object.entries(evaluated)) {
    if (val !== null && val !== undefined && val !== '') touch(k);
  }

  return { maxRow, maxCol };
}
