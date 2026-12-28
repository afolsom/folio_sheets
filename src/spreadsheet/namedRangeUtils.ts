import { formatSheetRefPrefix } from './rangePicker';
import { formatRangeA1 } from './tableUtils';
import type { NamedRange, NormalizedRange, WorkbookData } from './types';

const CELL_REF_RE = /^\$?[A-Za-z]{1,3}\$?[1-9][0-9]*$/;
const NAMED_RANGE_NAME_RE = /^[A-Za-z_][A-Za-z0-9_.]*$/;
const RESERVED_NAMES = new Set(['TRUE', 'FALSE']);

export function createNamedRangeId(): string {
  return `nr-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 7)}`;
}

export function normalizeRangeBounds(range: NormalizedRange): NormalizedRange {
  const minRow = Math.max(0, Math.min(Math.floor(range.minRow), Math.floor(range.maxRow)));
  const maxRow = Math.max(0, Math.max(Math.floor(range.minRow), Math.floor(range.maxRow)));
  const minCol = Math.max(0, Math.min(Math.floor(range.minCol), Math.floor(range.maxCol)));
  const maxCol = Math.max(0, Math.max(Math.floor(range.minCol), Math.floor(range.maxCol)));
  return { minRow, maxRow, minCol, maxCol };
}

export function validateNamedRangeName(
  rawName: string,
  existing: NamedRange[] | undefined,
  ignoreId?: string | null,
  existingTableNames?: string[],
): string | null {
  const trimmed = rawName.trim();
  if (!trimmed) return 'Enter a name for this range.';
  if (trimmed.length > 100) return 'Name must be 100 characters or fewer.';
  if (!NAMED_RANGE_NAME_RE.test(trimmed)) {
    return 'Start with a letter or underscore, and use only letters, numbers, underscores, or periods.';
  }
  const upper = trimmed.toUpperCase();
  if (RESERVED_NAMES.has(upper)) {
    return `"${trimmed}" is reserved and cannot be used as a range name.`;
  }
  if (CELL_REF_RE.test(trimmed)) {
    return `"${trimmed}" looks like a cell address. Pick a different name.`;
  }
  const conflictRange = (existing ?? []).find(
    (nr) => nr.id !== ignoreId && nr.name.toUpperCase() === upper,
  );
  if (conflictRange) {
    return `A named range called "${conflictRange.name}" already exists.`;
  }
  if (existingTableNames) {
    const conflictTable = existingTableNames.find((tn) => tn.toUpperCase() === upper);
    if (conflictTable) {
      return `A table called "${conflictTable}" already uses this name.`;
    }
  }
  return null;
}

export function findNamedRangeByName(
  name: string,
  workbook?: WorkbookData,
): NamedRange | undefined {
  if (!name || !workbook?.namedRanges || workbook.namedRanges.length === 0) return undefined;
  const upper = name.toUpperCase();
  return workbook.namedRanges.find((nr) => nr.name.toUpperCase() === upper);
}

export function formatNamedRangeTarget(
  nr: Pick<NamedRange, 'sheetId' | 'range'>,
  workbook?: WorkbookData,
): string {
  const sheet = workbook?.sheets.find((s) => s.id === nr.sheetId);
  const a1 = formatRangeA1(normalizeRangeBounds(nr.range));
  if (!sheet) return a1;
  return `${formatSheetRefPrefix(sheet.name)}${a1}`;
}

/**
 * Replaces standalone identifier occurrences matching `oldName` (case-insensitive)
 * with `newName` inside a formula, skipping:
 * - double-quoted string literals `"..."`
 * - bracketed structured table specs `[...]` (including nested `[@[Field]]`)
 * - function calls `NAME(`
 * - cross-sheet or table-qualified tokens (`Sheet!NAME` or `NAME[Col]`)
 */
export function renameNamedRangeInFormula(
  formula: string,
  oldName: string,
  newName: string,
): string {
  if (!formula.startsWith('=') || !oldName || !newName) return formula;
  const oldUpper = oldName.toUpperCase();
  if (oldUpper === newName.toUpperCase() && oldName === newName) return formula;

  let out = '';
  let i = 1;
  out += '=';

  while (i < formula.length) {
    const ch = formula[i];

    // String literal
    if (ch === '"') {
      let j = i + 1;
      while (j < formula.length) {
        if (formula[j] === '"') {
          if (formula[j + 1] === '"') j += 2;
          else {
            j++;
            break;
          }
        } else {
          j++;
        }
      }
      out += formula.slice(i, j);
      i = j;
      continue;
    }

    // Quoted sheet name literal `'My Sheet'!`
    if (ch === "'") {
      let j = i + 1;
      while (j < formula.length) {
        if (formula[j] === "'") {
          if (formula[j + 1] === "'") j += 2;
          else {
            j++;
            break;
          }
        } else {
          j++;
        }
      }
      out += formula.slice(i, j);
      i = j;
      continue;
    }

    // Bracketed structured table spec (supports nesting and `'X` escapes)
    if (ch === '[') {
      let depth = 1;
      let j = i + 1;
      while (j < formula.length && depth > 0) {
        if (formula[j] === "'" && j + 1 < formula.length && "[]#'@".includes(formula[j + 1])) {
          j += 2;
          continue;
        }
        if (formula[j] === '[') depth++;
        else if (formula[j] === ']') depth--;
        j++;
      }
      out += formula.slice(i, j);
      i = j;
      continue;
    }

    // Identifier token
    if (/[A-Za-z_]/.test(ch)) {
      let j = i + 1;
      while (j < formula.length && /[A-Za-z0-9_.]/.test(formula[j])) j++;
      const ident = formula.slice(i, j);

      // Look ahead past optional whitespace for '(' or '[' or '!'
      let look = j;
      while (look < formula.length && /\s/.test(formula[look])) look++;
      const nextCh = formula[look] ?? '';
      const prevCh = i > 0 ? formula[i - 1] : '';

      const isStandalone =
        prevCh !== '!' &&
        prevCh !== '$' &&
        prevCh !== '.' &&
        nextCh !== '(' &&
        nextCh !== '[' &&
        nextCh !== '!' &&
        nextCh !== ':';

      if (isStandalone && ident.toUpperCase() === oldUpper) {
        out += newName;
      } else {
        out += ident;
      }
      i = j;
      continue;
    }

    out += ch;
    i++;
  }

  return out;
}

export function sanitizeNamedRanges(
  raw: unknown,
  validSheetIds?: Set<string>,
): NamedRange[] {
  if (!Array.isArray(raw)) return [];
  const seenIds = new Set<string>();
  const seenNames = new Set<string>();
  const result: NamedRange[] = [];

  for (const item of raw) {
    if (!item || typeof item !== 'object') continue;
    const rec = item as Partial<NamedRange>;
    const id = typeof rec.id === 'string' && rec.id.trim() ? rec.id.trim() : '';
    const name = typeof rec.name === 'string' ? rec.name.trim() : '';
    const sheetId = typeof rec.sheetId === 'string' ? rec.sheetId.trim() : '';
    if (!id || !name || !sheetId) continue;
    if (!NAMED_RANGE_NAME_RE.test(name)) continue;
    if (RESERVED_NAMES.has(name.toUpperCase()) || CELL_REF_RE.test(name)) continue;
    if (validSheetIds && !validSheetIds.has(sheetId)) continue;
    const r = rec.range;
    if (
      !r ||
      typeof r.minRow !== 'number' ||
      typeof r.maxRow !== 'number' ||
      typeof r.minCol !== 'number' ||
      typeof r.maxCol !== 'number' ||
      !Number.isFinite(r.minRow) ||
      !Number.isFinite(r.maxRow) ||
      !Number.isFinite(r.minCol) ||
      !Number.isFinite(r.maxCol)
    ) {
      continue;
    }
    const upper = name.toUpperCase();
    if (seenIds.has(id) || seenNames.has(upper)) continue;
    seenIds.add(id);
    seenNames.add(upper);

    const comment =
      typeof rec.comment === 'string' && rec.comment.trim()
        ? rec.comment.trim().slice(0, 200)
        : undefined;

    result.push({
      id,
      name,
      sheetId,
      range: normalizeRangeBounds(r),
      ...(comment ? { comment } : {}),
    });
  }
  return result;
}

export function shiftNamedRangesOnInsertRow(
  namedRanges: NamedRange[] | undefined,
  sheetId: string,
  insertAt: number,
  count = 1,
): NamedRange[] | undefined {
  const n = Math.max(0, Math.floor(count));
  if (!namedRanges || namedRanges.length === 0 || n === 0) return namedRanges;
  let changed = false;
  const next = namedRanges.map((nr) => {
    if (nr.sheetId !== sheetId) return nr;
    const { minRow, maxRow, minCol, maxCol } = nr.range;
    if (insertAt > maxRow) return nr;
    changed = true;
    return {
      ...nr,
      range: {
        minRow: insertAt <= minRow ? minRow + n : minRow,
        maxRow: maxRow + n,
        minCol,
        maxCol,
      },
    };
  });
  return changed ? next : namedRanges;
}

export function shiftNamedRangesOnDeleteRow(
  namedRanges: NamedRange[] | undefined,
  sheetId: string,
  delAt: number,
): NamedRange[] | undefined {
  if (!namedRanges || namedRanges.length === 0) return namedRanges;
  let changed = false;
  const next: NamedRange[] = [];
  for (const nr of namedRanges) {
    if (nr.sheetId !== sheetId) {
      next.push(nr);
      continue;
    }
    const { minRow, maxRow, minCol, maxCol } = nr.range;
    if (delAt > maxRow) {
      next.push(nr);
      continue;
    }
    changed = true;
    if (delAt === minRow && delAt === maxRow) {
      // Single-row named range was deleted — clamp to same row index so user can fix or delete
      next.push({
        ...nr,
        range: { minRow: Math.max(0, minRow - (minRow > 0 ? 1 : 0)), maxRow: Math.max(0, minRow - (minRow > 0 ? 1 : 0)), minCol, maxCol },
      });
      continue;
    }
    const nextMin = delAt < minRow ? minRow - 1 : minRow;
    const nextMax = delAt <= maxRow ? maxRow - 1 : maxRow;
    next.push({
      ...nr,
      range: {
        minRow: Math.max(0, Math.min(nextMin, nextMax)),
        maxRow: Math.max(0, Math.max(nextMin, nextMax)),
        minCol,
        maxCol,
      },
    });
  }
  return changed ? next : namedRanges;
}

export function shiftNamedRangesOnInsertCol(
  namedRanges: NamedRange[] | undefined,
  sheetId: string,
  insertAt: number,
  count = 1,
): NamedRange[] | undefined {
  const n = Math.max(0, Math.floor(count));
  if (!namedRanges || namedRanges.length === 0 || n === 0) return namedRanges;
  let changed = false;
  const next = namedRanges.map((nr) => {
    if (nr.sheetId !== sheetId) return nr;
    const { minRow, maxRow, minCol, maxCol } = nr.range;
    if (insertAt > maxCol) return nr;
    changed = true;
    return {
      ...nr,
      range: {
        minRow,
        maxRow,
        minCol: insertAt <= minCol ? minCol + n : minCol,
        maxCol: maxCol + n,
      },
    };
  });
  return changed ? next : namedRanges;
}

export function shiftNamedRangesOnDeleteCol(
  namedRanges: NamedRange[] | undefined,
  sheetId: string,
  delAt: number,
): NamedRange[] | undefined {
  if (!namedRanges || namedRanges.length === 0) return namedRanges;
  let changed = false;
  const next: NamedRange[] = [];
  for (const nr of namedRanges) {
    if (nr.sheetId !== sheetId) {
      next.push(nr);
      continue;
    }
    const { minRow, maxRow, minCol, maxCol } = nr.range;
    if (delAt > maxCol) {
      next.push(nr);
      continue;
    }
    changed = true;
    if (delAt === minCol && delAt === maxCol) {
      next.push({
        ...nr,
        range: { minRow, maxRow, minCol: Math.max(0, minCol - (minCol > 0 ? 1 : 0)), maxCol: Math.max(0, minCol - (minCol > 0 ? 1 : 0)) },
      });
      continue;
    }
    const nextMin = delAt < minCol ? minCol - 1 : minCol;
    const nextMax = delAt <= maxCol ? maxCol - 1 : maxCol;
    next.push({
      ...nr,
      range: {
        minRow,
        maxRow,
        minCol: Math.max(0, Math.min(nextMin, nextMax)),
        maxCol: Math.max(0, Math.max(nextMin, nextMax)),
      },
    });
  }
  return changed ? next : namedRanges;
}
