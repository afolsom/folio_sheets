import {
  cellKey,
  colIndexToLetter,
  evaluateSheetWithSpills,
  formatDisplayValue,
  parseCellRef,
} from './formulaEngine';
import type { EvalValue, NormalizedRange, SheetData, WorkbookData } from './types';

export type FindReplaceScope = 'range' | 'current-sheet' | 'selected-sheets' | 'workbook';
export type FindReplaceTarget = 'values' | 'formulas' | 'both';

export interface FindReplaceOptions {
  query: string;
  replacement: string;
  scope: FindReplaceScope;
  target: FindReplaceTarget;
  caseSensitive: boolean;
  matchEntireCell: boolean;
  useRegex: boolean;
  /** Snapshotted selection range (normalized) used when scope === 'range' */
  range?: NormalizedRange | null;
  /** Owning sheet ID for `range` when scope === 'range' */
  rangeSheetId?: string;
  /** Sheet IDs included when scope === 'selected-sheets' */
  selectedSheetIds: string[];
}

export interface FindMatchItem {
  sheetId: string;
  sheetName: string;
  row: number;
  col: number;
  address: string;
  isFormula: boolean;
  raw: string;
  displayValue: string;
  preview: string;
}

export interface FindMatchesResult {
  matches: FindMatchItem[];
  error?: string;
}

export interface ReplaceAllResult {
  workbook: WorkbookData;
  replacedCount: number;
  skippedFormulas: number;
  affectedSheets: number;
  error?: string;
}

export interface ReplaceSingleResult {
  workbook: WorkbookData;
  replaced: boolean;
  skippedFormula: boolean;
  error?: string;
}

interface CompiledPattern {
  testRegex: RegExp | null;
  replaceRegex: RegExp | null;
  error?: string;
}

function escapeRegExp(literal: string): string {
  return literal.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function compilePattern(
  query: string,
  caseSensitive: boolean,
  matchEntireCell: boolean,
  useRegex: boolean,
): CompiledPattern {
  if (!query) {
    return { testRegex: null, replaceRegex: null };
  }
  const core = useRegex ? query : escapeRegExp(query);
  const body = matchEntireCell ? `^(?:${core})$` : core;
  const testFlags = caseSensitive ? '' : 'i';
  const replaceFlags = caseSensitive ? 'g' : 'gi';
  try {
    return {
      testRegex: new RegExp(body, testFlags),
      replaceRegex: new RegExp(body, replaceFlags),
    };
  } catch (err) {
    return {
      testRegex: null,
      replaceRegex: null,
      error: err instanceof Error ? `Invalid regex: ${err.message}` : 'Invalid regular expression',
    };
  }
}

function applyReplacement(
  source: string,
  replaceRegex: RegExp,
  replacement: string,
  useRegex: boolean,
): string {
  replaceRegex.lastIndex = 0;
  if (useRegex) {
    return source.replace(replaceRegex, replacement);
  }
  // Callback avoids interpreting `$&`, `$1`, `$$` in literal replacements.
  return source.replace(replaceRegex, () => replacement);
}

function getSheetsInScope(
  workbook: WorkbookData,
  activeSheetId: string,
  options: FindReplaceOptions,
): SheetData[] {
  const dataSheets = workbook.sheets.filter((s) => !s.dashboard);
  if (options.scope === 'range') {
    const targetId = options.rangeSheetId ?? activeSheetId;
    return dataSheets.filter((s) => s.id === targetId);
  }
  if (options.scope === 'current-sheet') {
    return dataSheets.filter((s) => s.id === activeSheetId);
  }
  if (options.scope === 'selected-sheets') {
    const selectedSet = new Set(options.selectedSheetIds);
    return dataSheets.filter((s) => selectedSet.has(s.id));
  }
  return dataSheets;
}

function collectCandidateCoords(
  sheet: SheetData,
  evalValues: Record<string, EvalValue> | null,
  range: NormalizedRange | null,
  includeSpills: boolean,
): Array<{ key: string; row: number; col: number }> {
  const seen = new Set<string>();
  const coords: Array<{ key: string; row: number; col: number }> = [];

  const pushKey = (key: string) => {
    if (seen.has(key)) return;
    const ref = parseCellRef(key);
    if (!ref) return;
    if (ref.row < 0 || ref.row >= sheet.rowCount || ref.col < 0 || ref.col >= sheet.colCount) return;
    if (
      range &&
      (ref.row < range.minRow ||
        ref.row > range.maxRow ||
        ref.col < range.minCol ||
        ref.col > range.maxCol)
    ) {
      return;
    }
    seen.add(key);
    coords.push({ key, row: ref.row, col: ref.col });
  };

  for (const key of Object.keys(sheet.cells)) {
    pushKey(key);
  }
  if (includeSpills && evalValues) {
    for (const key of Object.keys(evalValues)) {
      pushKey(key);
    }
  }

  coords.sort((a, b) => (a.row !== b.row ? a.row - b.row : a.col - b.col));
  return coords;
}

function getEvalValuesForSheet(
  sheet: SheetData,
  workbook: WorkbookData,
  activeSheetId: string,
  activeEvaluated: Record<string, EvalValue>,
  target: FindReplaceTarget,
): Record<string, EvalValue> | null {
  if (target === 'formulas') return null;
  if (sheet.id === activeSheetId) return activeEvaluated;
  return evaluateSheetWithSpills(sheet, workbook).values;
}

function matchCell(
  raw: string,
  displayValue: string,
  isFormula: boolean,
  target: FindReplaceTarget,
  testRegex: RegExp,
): { matched: boolean; preview: string } {
  if (target === 'formulas') {
    if (!isFormula) return { matched: false, preview: '' };
    return testRegex.test(raw) ? { matched: true, preview: raw } : { matched: false, preview: '' };
  }

  if (target === 'values') {
    if (isFormula) {
      return displayValue !== '' && testRegex.test(displayValue)
        ? { matched: true, preview: displayValue }
        : { matched: false, preview: '' };
    }
    if (raw !== '' && testRegex.test(raw)) {
      return { matched: true, preview: raw };
    }
    if (displayValue !== '' && displayValue !== raw && testRegex.test(displayValue)) {
      return { matched: true, preview: displayValue };
    }
    return { matched: false, preview: '' };
  }

  // target === 'both'
  if (raw !== '' && testRegex.test(raw)) {
    return { matched: true, preview: raw };
  }
  if (displayValue !== '' && displayValue !== raw && testRegex.test(displayValue)) {
    return { matched: true, preview: displayValue };
  }
  return { matched: false, preview: '' };
}

export function formatRangeRef(range: NormalizedRange): string {
  const start = `${colIndexToLetter(range.minCol)}${range.minRow + 1}`;
  const end = `${colIndexToLetter(range.maxCol)}${range.maxRow + 1}`;
  return start === end ? start : `${start}:${end}`;
}

export function findAllMatches(
  workbook: WorkbookData,
  activeSheetId: string,
  activeEvaluated: Record<string, EvalValue>,
  options: FindReplaceOptions,
): FindMatchesResult {
  const compiled = compilePattern(
    options.query,
    options.caseSensitive,
    options.matchEntireCell,
    options.useRegex,
  );
  if (compiled.error) return { matches: [], error: compiled.error };
  if (!compiled.testRegex) return { matches: [] };

  const sheets = getSheetsInScope(workbook, activeSheetId, options);
  const range = options.scope === 'range' ? (options.range ?? null) : null;
  const matches: FindMatchItem[] = [];

  for (const sheet of sheets) {
    const evalValues = getEvalValuesForSheet(
      sheet,
      workbook,
      activeSheetId,
      activeEvaluated,
      options.target,
    );
    const coords = collectCandidateCoords(
      sheet,
      evalValues,
      range,
      options.target !== 'formulas',
    );

    for (const { key, row, col } of coords) {
      const cell = sheet.cells[key];
      const evalVal = evalValues ? evalValues[key] : undefined;
      if (!cell && evalVal == null) continue;
      const raw = cell?.raw ?? '';
      const isFormula = raw.startsWith('=');
      const displayValue =
        options.target === 'formulas' ? '' : formatDisplayValue(evalVal ?? null, cell?.style);
      const res = matchCell(raw, displayValue, isFormula, options.target, compiled.testRegex);
      if (!res.matched) continue;
      matches.push({
        sheetId: sheet.id,
        sheetName: sheet.name,
        row,
        col,
        address: key,
        isFormula,
        raw,
        displayValue,
        preview: res.preview,
      });
    }
  }

  return { matches };
}

export function applyReplaceAll(
  workbook: WorkbookData,
  activeSheetId: string,
  activeEvaluated: Record<string, EvalValue>,
  options: FindReplaceOptions,
): ReplaceAllResult {
  const compiled = compilePattern(
    options.query,
    options.caseSensitive,
    options.matchEntireCell,
    options.useRegex,
  );
  if (compiled.error) {
    return {
      workbook,
      replacedCount: 0,
      skippedFormulas: 0,
      affectedSheets: 0,
      error: compiled.error,
    };
  }
  if (!compiled.testRegex || !compiled.replaceRegex) {
    return { workbook, replacedCount: 0, skippedFormulas: 0, affectedSheets: 0 };
  }

  const targetSheets = getSheetsInScope(workbook, activeSheetId, options);
  const targetSheetIds = new Set(targetSheets.map((s) => s.id));
  const range = options.scope === 'range' ? (options.range ?? null) : null;

  let replacedCount = 0;
  let skippedFormulas = 0;
  let affectedSheets = 0;

  const nextSheets = workbook.sheets.map((sheet) => {
    if (!targetSheetIds.has(sheet.id)) return sheet;

    const evalValues =
      options.target === 'values'
        ? getEvalValuesForSheet(sheet, workbook, activeSheetId, activeEvaluated, 'values')
        : null;
    const coords = collectCandidateCoords(sheet, null, range, false);
    let nextCells: SheetData['cells'] | null = null;
    let sheetReplaced = 0;

    for (const { key } of coords) {
      const cell = sheet.cells[key];
      if (!cell) continue;
      const raw = cell.raw;
      const isFormula = raw.startsWith('=');

      if (options.target === 'values' && isFormula) {
        if (evalValues) {
          const disp = formatDisplayValue(evalValues[key] ?? null, cell.style);
          if (disp !== '' && compiled.testRegex!.test(disp)) {
            skippedFormulas++;
          }
        }
        continue;
      }

      if (options.target === 'formulas' && !isFormula) continue;

      if (!compiled.testRegex!.test(raw)) continue;
      const nextRaw = applyReplacement(
        raw,
        compiled.replaceRegex!,
        options.replacement,
        options.useRegex,
      );
      if (nextRaw === raw) continue;

      if (!nextCells) nextCells = { ...sheet.cells };
      nextCells[key] = { ...cell, raw: nextRaw };
      sheetReplaced++;
    }

    if (!nextCells || sheetReplaced === 0) return sheet;
    replacedCount += sheetReplaced;
    affectedSheets++;
    return { ...sheet, cells: nextCells };
  });

  if (replacedCount === 0) {
    return { workbook, replacedCount: 0, skippedFormulas, affectedSheets: 0 };
  }
  return {
    workbook: { ...workbook, sheets: nextSheets },
    replacedCount,
    skippedFormulas,
    affectedSheets,
  };
}

export function applyReplaceSingle(
  workbook: WorkbookData,
  match: FindMatchItem,
  options: FindReplaceOptions,
): ReplaceSingleResult {
  const compiled = compilePattern(
    options.query,
    options.caseSensitive,
    options.matchEntireCell,
    options.useRegex,
  );
  if (compiled.error) {
    return { workbook, replaced: false, skippedFormula: false, error: compiled.error };
  }
  if (!compiled.testRegex || !compiled.replaceRegex) {
    return { workbook, replaced: false, skippedFormula: false };
  }

  const sheetIdx = workbook.sheets.findIndex((s) => s.id === match.sheetId);
  if (sheetIdx < 0) return { workbook, replaced: false, skippedFormula: false };
  const sheet = workbook.sheets[sheetIdx];
  const key = cellKey(match.row, match.col);
  const cell = sheet.cells[key];
  if (!cell) return { workbook, replaced: false, skippedFormula: false };

  const isFormula = cell.raw.startsWith('=');
  if (options.target === 'values' && isFormula) {
    return { workbook, replaced: false, skippedFormula: true };
  }
  if (options.target === 'formulas' && !isFormula) {
    return { workbook, replaced: false, skippedFormula: false };
  }
  if (!compiled.testRegex.test(cell.raw)) {
    return { workbook, replaced: false, skippedFormula: false };
  }

  const nextRaw = applyReplacement(
    cell.raw,
    compiled.replaceRegex,
    options.replacement,
    options.useRegex,
  );
  if (nextRaw === cell.raw) {
    return { workbook, replaced: false, skippedFormula: false };
  }

  const nextSheets = workbook.sheets.slice();
  nextSheets[sheetIdx] = {
    ...sheet,
    cells: {
      ...sheet.cells,
      [key]: { ...cell, raw: nextRaw },
    },
  };
  return {
    workbook: { ...workbook, sheets: nextSheets },
    replaced: true,
    skippedFormula: false,
  };
}
