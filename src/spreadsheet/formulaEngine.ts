import {
  sanitizeCellLinkUrl,
} from './linkUtils';
import { sanitizeCustomForms } from './customFormUtils';
import { sanitizeProtections } from './protectionUtils';
import type {
  CellAddress,
  CellData,
  CellStyle,
  ConditionalCellOperator,
  ConditionalColorScalePreset,
  ConditionalFormatRule,
  ConditionalFormatStyle,
  ConditionalRuleKind,
  DashboardCanvasPlacement,
  DashboardLayoutMode,
  DashboardTableFilter,
  EvalValue,
  NormalizedRange,
  SelectionRange,
  SheetData,
  SheetEvalResult,
  SpillRangeInfo,
  WorkbookData,
} from './types';
import { sanitizeSheetComments } from './commentUtils';
import { cloneCanvasPlacements } from './dashboardCanvas';
import { sanitizeWorkbookDropdowns } from './dropdownUtils';
import { getFormulaDoc } from './formulaDocs';
import {
  evalLambdaCall,
  isLambdaKeyword,
  validateLambdaBodySyntax,
} from './lambdaEngine';
import { sanitizeNamedFunctions } from './namedFunctionUtils';
import { sanitizeNamedRanges } from './namedRangeUtils';
import { evaluatePivotBy, isPivotByAggregator } from './pivotBy';
import {
  cleanColumnDropdownsMap,
  findTableByName,
  resolveStructuredReference,
} from './tableUtils';
import {
  type ParsedDate,
  addMonthsToDate,
  buildHolidayDaySet,
  computeDateDif,
  computeDays360,
  computeIsoWeekNum,
  computeNetworkdays,
  computeWeekNum,
  computeWeekday,
  computeWorkday,
  computeYearFrac,
  endOfMonthDate,
  formatDateByStyle,
  formatIsoDate,
  formatIsoTime,
  formatValueWithTextPattern,
  isTemporalFormat,
  makeDateIsoFromParts,
  makeTimeIsoFromParts,
  parseDateOrTimestamp,
  parseDateString,
  parsedDateToSerial,
  parsedDateToUtcDay,
  requireDate,
  serialToParsedDate,
  utcDayToParsedDate,
} from './dateFunctions';

export const DEFAULT_ROW_COUNT = 50;
export const DEFAULT_COL_COUNT = 26;
export const DEFAULT_COL_WIDTH = 112;
export const DEFAULT_ROW_HEIGHT = 28;

const COL_LETTER_CACHE: string[] = [];

export function colIndexToLetter(col: number): string {
  if (col >= 0 && col < 256 && COL_LETTER_CACHE[col] !== undefined) {
    return COL_LETTER_CACHE[col];
  }
  let result = '';
  let n = col;
  while (n >= 0) {
    result = String.fromCharCode((n % 26) + 65) + result;
    n = Math.floor(n / 26) - 1;
  }
  if (col >= 0 && col < 256) {
    COL_LETTER_CACHE[col] = result;
  }
  return result;
}

export function colLetterToIndex(letter: string): number {
  let result = 0;
  const upper = letter.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    result = result * 26 + (upper.charCodeAt(i) - 64);
  }
  return result - 1;
}

export function cellKey(row: number, col: number): string {
  return `${colIndexToLetter(col)}${row + 1}`;
}

export function parseCellRef(ref: string): { row: number; col: number; absCol: boolean; absRow: boolean } | null {
  const match = ref.trim().match(/^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,6})$/);
  if (!match) return null;
  const absCol = match[1] === '$';
  const col = colLetterToIndex(match[2]);
  const absRow = match[3] === '$';
  const row = parseInt(match[4], 10) - 1;
  if (row < 0 || col < 0 || col > 16383) return null;
  return { row, col, absCol, absRow };
}

export function normalizeRange(range: SelectionRange): NormalizedRange {
  return {
    minRow: Math.min(range.start.row, range.end.row),
    maxRow: Math.max(range.start.row, range.end.row),
    minCol: Math.min(range.start.col, range.end.col),
    maxCol: Math.max(range.start.col, range.end.col),
  };
}

export function formatRangeLabel(range: SelectionRange): string {
  const n = normalizeRange(range);
  const a = cellKey(n.minRow, n.minCol);
  const b = cellKey(n.maxRow, n.maxCol);
  return a === b ? a : `${a}:${b}`;
}

export function isErrorValue(val: EvalValue): val is { error: string } {
  return typeof val === 'object' && val !== null && 'error' in val;
}

// --- Formula Tokenizer & Recursive-Descent Parser ---

type TokenType =
  | 'number'
  | 'string'
  | 'ref'
  | 'ident'
  | 'structref'
  | 'bool'
  | 'op'
  | 'lparen'
  | 'rparen'
  | 'lbrace'
  | 'rbrace'
  | 'comma'
  | 'semicolon'
  | 'colon'
  | 'hash'
  | 'percent'
  | 'eof';

interface Token {
  type: TokenType;
  value: string;
}

function tokenize(input: string): Token[] {
  const tokens: Token[] = [];
  let i = 0;
  const len = input.length;

  while (i < len) {
    const ch = input[i];
    if (/\s/.test(ch)) {
      i++;
      continue;
    }

    if (ch === '"') {
      let str = '';
      i++;
      while (i < len) {
        if (input[i] === '"') {
          if (input[i + 1] === '"') {
            str += '"';
            i += 2;
          } else {
            i++;
            break;
          }
        } else {
          str += input[i++];
        }
      }
      tokens.push({ type: 'string', value: str });
      continue;
    }

    if (/\d/.test(ch) || (ch === '.' && i + 1 < len && /\d/.test(input[i + 1]))) {
      let num = '';
      while (i < len && /[\d.]/.test(input[i])) {
        num += input[i++];
      }
      if (i < len && (input[i] === 'e' || input[i] === 'E')) {
        num += input[i++];
        if (i < len && (input[i] === '+' || input[i] === '-')) num += input[i++];
        while (i < len && /\d/.test(input[i])) num += input[i++];
      }
      tokens.push({ type: 'number', value: num });
      continue;
    }

    if (ch === '(') {
      tokens.push({ type: 'lparen', value: '(' });
      i++;
      continue;
    }
    if (ch === ')') {
      tokens.push({ type: 'rparen', value: ')' });
      i++;
      continue;
    }
    if (ch === '{') {
      tokens.push({ type: 'lbrace', value: '{' });
      i++;
      continue;
    }
    if (ch === '}') {
      tokens.push({ type: 'rbrace', value: '}' });
      i++;
      continue;
    }
    if (ch === ',') {
      tokens.push({ type: 'comma', value: ',' });
      i++;
      continue;
    }
    if (ch === ';') {
      tokens.push({ type: 'semicolon', value: ';' });
      i++;
      continue;
    }
    if (ch === ':') {
      tokens.push({ type: 'colon', value: ':' });
      i++;
      continue;
    }
    if (ch === '#') {
      tokens.push({ type: 'hash', value: '#' });
      i++;
      continue;
    }
    if (ch === '%') {
      tokens.push({ type: 'percent', value: '%' });
      i++;
      continue;
    }

    const two = input.slice(i, i + 2);
    if (two === '<=' || two === '>=' || two === '<>') {
      tokens.push({ type: 'op', value: two });
      i += 2;
      continue;
    }
    if ('+-*/^&=<>\u2212'.includes(ch)) {
      tokens.push({ type: 'op', value: ch === '\u2212' ? '-' : ch });
      i++;
      continue;
    }

    const readBracketSpec = (): string => {
      i++; // consume outer '['
      const start = i;
      let depth = 1;
      while (i < len && depth > 0) {
        const c = input[i];
        if (c === "'" && i + 1 < len && "[]#'@".includes(input[i + 1])) {
          i += 2;
          continue;
        }
        if (c === '[') depth++;
        else if (c === ']') depth--;
        if (depth > 0) i++;
      }
      if (depth !== 0) throw new Error('#ERROR!');
      const spec = input.slice(start, i);
      i++; // consume matching outer ']'
      return spec;
    };

    if (ch === '[') {
      tokens.push({ type: 'structref', value: readBracketSpec() });
      continue;
    }

    if (/[A-Za-z_$]/.test(ch)) {
      let ident = '';
      while (i < len && /[A-Za-z0-9_$.]/.test(input[i])) {
        ident += input[i++];
      }
      const upper = ident.toUpperCase();
      if (upper === 'TRUE' || upper === 'FALSE') {
        tokens.push({ type: 'bool', value: upper });
      } else if (parseCellRef(ident) && (i >= len || (input[i] !== '(' && input[i] !== '['))) {
        tokens.push({ type: 'ref', value: upper });
      } else {
        tokens.push({ type: 'ident', value: upper });
        if (i < len && input[i] === '[') {
          tokens.push({ type: 'structref', value: readBracketSpec() });
        }
      }
      continue;
    }

    throw new Error('#ERROR!');
  }

  tokens.push({ type: 'eof', value: '' });
  return tokens;
}

export function validateNamedFunctionBodySyntax(body: string): string | null {
  return validateLambdaBodySyntax(body, tokenize);
}

const EXTRA_BUILTINS = new Set(['IF', 'IFERROR', 'IFNA', 'IFS', 'PIVOTBY', 'AVG', 'CEIL', 'CONCATENATE']);

function isBuiltinSpreadsheetFunction(upperName: string): boolean {
  if (isLambdaKeyword(upperName)) return false;
  return EXTRA_BUILTINS.has(upperName) || Boolean(getFormulaDoc(upperName)) || isPivotByAggregator(upperName);
}

function addSubScalar(op: '+' | '-', lv: EvalValue, rv: EvalValue): EvalValue {
  if (isErrorValue(lv)) return lv;
  if (isErrorValue(rv)) return rv;

  const dateL = tryParseDateOperand(lv);
  const dateR = tryParseDateOperand(rv);

  if (dateL && dateR && op === '-') {
    if (!dateL.hasTime && !dateR.hasTime) {
      return parsedDateToUtcDay(dateL) - parsedDateToUtcDay(dateR);
    }
    return parsedDateToSerial(dateL) - parsedDateToSerial(dateR);
  }

  if (dateL && !dateR) {
    const delta = toNumber(rv);
    return addCalendarDaysToDate(dateL, op === '+' ? delta : -delta);
  }

  if (!dateL && dateR && op === '+') {
    const delta = toNumber(lv);
    return addCalendarDaysToDate(dateR, delta);
  }

  const a = toNumber(lv);
  const b = toNumber(rv);
  return op === '+' ? a + b : a - b;
}

type EvalMatrix = EvalValue[][];

const MAX_ARRAY_CELLS = 50000;

function isMultiCell(m: EvalMatrix): boolean {
  return m.length > 1 || (m[0]?.length ?? 0) > 1;
}

function scalarMatrix(v: EvalValue): EvalMatrix {
  return [[v]];
}

function matrixScalar(m: EvalMatrix): EvalValue {
  return m[0]?.[0] ?? null;
}

function matrixFlatten(m: EvalMatrix): EvalValue[] {
  const out: EvalValue[] = [];
  for (let r = 0; r < m.length; r++) {
    const row = m[r];
    for (let c = 0; c < row.length; c++) {
      out.push(row[c]);
    }
  }
  return out;
}

function flattenArgs(args: EvalMatrix[]): EvalValue[] {
  const out: EvalValue[] = [];
  for (const m of args) {
    for (let r = 0; r < m.length; r++) {
      const row = m[r];
      for (let c = 0; c < row.length; c++) {
        out.push(row[c]);
      }
    }
  }
  return out;
}

function hstackMatrices(matrices: EvalMatrix[]): EvalMatrix {
  if (matrices.length === 0) return scalarMatrix({ error: '#VALUE!' });
  if (matrices.length === 1) return matrices[0];
  const maxRows = Math.max(...matrices.map((m) => m.length));
  const totalCols = matrices.reduce((s, m) => s + (m[0]?.length ?? 0), 0);
  if (maxRows === 0 || totalCols === 0) return scalarMatrix({ error: '#VALUE!' });
  if (maxRows * totalCols > MAX_ARRAY_CELLS) return scalarMatrix({ error: '#NUM!' });
  const out: EvalMatrix = [];
  for (let r = 0; r < maxRows; r++) {
    const row: EvalValue[] = [];
    for (const m of matrices) {
      const cols = m[0]?.length ?? 0;
      if (r < m.length) {
        for (let c = 0; c < cols; c++) row.push(m[r][c]);
      } else {
        for (let c = 0; c < cols; c++) row.push({ error: '#N/A' });
      }
    }
    out.push(row);
  }
  return out;
}

function vstackMatrices(matrices: EvalMatrix[]): EvalMatrix {
  if (matrices.length === 0) return scalarMatrix({ error: '#VALUE!' });
  if (matrices.length === 1) return matrices[0];
  const maxCols = Math.max(...matrices.map((m) => m[0]?.length ?? 0));
  const totalRows = matrices.reduce((s, m) => s + m.length, 0);
  if (totalRows === 0 || maxCols === 0) return scalarMatrix({ error: '#VALUE!' });
  if (totalRows * maxCols > MAX_ARRAY_CELLS) return scalarMatrix({ error: '#NUM!' });
  const out: EvalMatrix = [];
  for (const m of matrices) {
    for (const row of m) {
      const next = [...row];
      while (next.length < maxCols) next.push({ error: '#N/A' });
      out.push(next);
    }
  }
  return out;
}

function toNumber(v: EvalValue): number {
  if (isErrorValue(v)) throw new Error(v.error);
  if (v === null || v === '') return 0;
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  const cleaned = v.replace(/[$,\s]/g, '');
  if (cleaned === '') return 0;
  if (cleaned.endsWith('%')) {
    const p = Number(cleaned.slice(0, -1));
    if (!Number.isNaN(p)) return p / 100;
  }
  const n = Number(cleaned);
  if (Number.isNaN(n)) throw new Error('#VALUE!');
  return n;
}

function toNumberStrictOrNull(v: EvalValue): number | null {
  if (v === null || v === '' || typeof v === 'boolean') return null;
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  if (isErrorValue(v)) return null;
  const trimmed = v.trim();
  if (trimmed === '') return null;
  const n = Number(trimmed.replace(/[$,\s]/g, ''));
  return Number.isFinite(n) ? n : null;
}

function tryParseDateOperand(v: EvalValue): ParsedDate | null {
  if (typeof v !== 'string') return null;
  const trimmed = v.trim();
  if (!trimmed) return null;
  // Never treat numeric, currency, or percentage strings as dates
  if (toNumberStrictOrNull(trimmed) !== null) return null;
  if (/^[+-]?\d+(?:\.\d+)?%$/.test(trimmed)) return null;
  const pd = parseDateString(trimmed);
  if (!pd || pd.timeOnly) return null;
  return pd;
}

function addCalendarDaysToDate(pd: ParsedDate, deltaDays: number): EvalValue {
  if (!Number.isFinite(deltaDays)) return { error: '#NUM!' };
  // Whole-day offsets operate strictly in UTC calendar days so DST never shifts dates
  if (Number.isInteger(deltaDays)) {
    const shifted = utcDayToParsedDate(parsedDateToUtcDay(pd) + deltaDays);
    if (shifted.year < 1 || shifted.year > 9999) return { error: '#NUM!' };
    if (pd.hasTime) {
      return `${formatIsoDate(shifted.year, shifted.month, shifted.day)} ${formatIsoTime(pd.hour, pd.minute, pd.second)}`;
    }
    return formatIsoDate(shifted.year, shifted.month, shifted.day);
  }
  const shifted = serialToParsedDate(parsedDateToSerial(pd) + deltaDays);
  if (!shifted || shifted.year < 1 || shifted.year > 9999) return { error: '#NUM!' };
  if (shifted.hasTime || pd.hasTime) {
    return `${formatIsoDate(shifted.year, shifted.month, shifted.day)} ${formatIsoTime(shifted.hour, shifted.minute, shifted.second)}`;
  }
  return formatIsoDate(shifted.year, shifted.month, shifted.day);
}

function toString(v: EvalValue): string {
  if (isErrorValue(v)) throw new Error(v.error);
  if (v === null) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  return String(v);
}

function toBool(v: EvalValue): boolean {
  if (isErrorValue(v)) throw new Error(v.error);
  if (typeof v === 'boolean') return v;
  if (v === null || v === '') return false;
  return toNumber(v) !== 0;
}

function safeEvalScalar(fn: () => EvalValue): EvalValue {
  try {
    return fn();
  } catch (err) {
    const msg = err instanceof Error ? err.message : '#ERROR!';
    return { error: msg.startsWith('#') ? msg : '#ERROR!' };
  }
}

function broadcastUnary(m: EvalMatrix, fn: (a: EvalValue) => EvalValue): EvalMatrix {
  return m.map((row) => row.map((v) => safeEvalScalar(() => fn(v))));
}

function broadcastBinary(
  a: EvalMatrix,
  b: EvalMatrix,
  fn: (va: EvalValue, vb: EvalValue) => EvalValue,
): EvalMatrix {
  const ar = a.length;
  const ac = a[0]?.length ?? 0;
  const br = b.length;
  const bc = b[0]?.length ?? 0;
  const rows = Math.max(ar, br);
  const cols = Math.max(ac, bc);
  if (rows * cols > MAX_ARRAY_CELLS) return scalarMatrix({ error: '#NUM!' });

  const out: EvalMatrix = [];
  for (let r = 0; r < rows; r++) {
    const row: EvalValue[] = [];
    for (let c = 0; c < cols; c++) {
      const aHas = (ar === 1 || r < ar) && (ac === 1 || c < ac);
      const bHas = (br === 1 || r < br) && (bc === 1 || c < bc);
      if (!aHas || !bHas) {
        row.push({ error: '#N/A' });
        continue;
      }
      const va = a[ar === 1 ? 0 : r][ac === 1 ? 0 : c];
      const vb = b[br === 1 ? 0 : r][bc === 1 ? 0 : c];
      row.push(safeEvalScalar(() => fn(va, vb)));
    }
    out.push(row);
  }
  return out;
}

function broadcastArgs(args: EvalMatrix[], fn: (vals: EvalValue[]) => EvalValue): EvalMatrix {
  let rows = 1;
  let cols = 1;
  for (const m of args) {
    rows = Math.max(rows, m.length);
    cols = Math.max(cols, m[0]?.length ?? 0);
  }
  if (rows * cols > MAX_ARRAY_CELLS) return scalarMatrix({ error: '#NUM!' });

  const out: EvalMatrix = [];
  for (let r = 0; r < rows; r++) {
    const row: EvalValue[] = [];
    for (let c = 0; c < cols; c++) {
      const vals: EvalValue[] = [];
      let missing = false;
      for (const m of args) {
        const mr = m.length;
        const mc = m[0]?.length ?? 0;
        if ((mr !== 1 && r >= mr) || (mc !== 1 && c >= mc)) {
          missing = true;
          break;
        }
        vals.push(m[mr === 1 ? 0 : r][mc === 1 ? 0 : c]);
      }
      row.push(missing ? { error: '#N/A' } : safeEvalScalar(() => fn(vals)));
    }
    out.push(row);
  }
  return out;
}

function matchesCriteria(value: EvalValue, criteria: EvalValue): boolean {
  if (isErrorValue(value)) return false;
  if (typeof criteria === 'string') {
    const trimmed = criteria.trim();
    const match = trimmed.match(/^(>=|<=|<>|>|<|=)(.*)$/);
    if (match) {
      const op = match[1];
      const rhsRaw = match[2].trim();
      const rhsNum = Number(rhsRaw);
      const lhsNum = toNumberStrictOrNull(value);
      if (!Number.isNaN(rhsNum) && lhsNum !== null && rhsRaw !== '') {
        if (op === '>=') return lhsNum >= rhsNum;
        if (op === '<=') return lhsNum <= rhsNum;
        if (op === '>') return lhsNum > rhsNum;
        if (op === '<') return lhsNum < rhsNum;
        if (op === '<>') return lhsNum !== rhsNum;
        if (op === '=') return lhsNum === rhsNum;
      }
      const lhsStr = (value === null ? '' : String(value)).toLowerCase();
      const rhsStr = rhsRaw.toLowerCase();
      if (op === '<>') return lhsStr !== rhsStr;
      if (op === '=') return lhsStr === rhsStr;
      return false;
    }
    const critLower = trimmed.toLowerCase();
    const valStr = (value === null ? '' : String(value)).toLowerCase();
    if (critLower.includes('*') || critLower.includes('?')) {
      const re = new RegExp(
        '^' +
          critLower
            .replace(/[.+^${}()|[\]\\]/g, '\\$&')
            .replace(/\*/g, '.*')
            .replace(/\?/g, '.') +
          '$',
      );
      return re.test(valStr);
    }
    const cNum = Number(trimmed);
    const vNum = toNumberStrictOrNull(value);
    if (trimmed !== '' && !Number.isNaN(cNum) && vNum !== null) {
      return vNum === cNum;
    }
    return valStr === critLower;
  }
  if (typeof criteria === 'number') {
    const vNum = toNumberStrictOrNull(value);
    return vNum !== null && vNum === criteria;
  }
  return value === criteria;
}

function compareValues(a: EvalValue, b: EvalValue): number {
  const na = toNumberStrictOrNull(a);
  const nb = toNumberStrictOrNull(b);
  if (na !== null && nb !== null) return na - nb;
  return String(a ?? '').toLowerCase().localeCompare(String(b ?? '').toLowerCase());
}

function compareForSort(a: EvalValue, b: EvalValue): number {
  const aBlank = a === null || a === '';
  const bBlank = b === null || b === '';
  if (aBlank && bBlank) return 0;
  if (aBlank) return 1;
  if (bBlank) return -1;
  const aErr = isErrorValue(a);
  const bErr = isErrorValue(b);
  if (aErr && bErr) return a.error.localeCompare(b.error);
  if (aErr) return 1;
  if (bErr) return -1;
  const na = typeof a === 'number' ? a : toNumberStrictOrNull(a);
  const nb = typeof b === 'number' ? b : toNumberStrictOrNull(b);
  if (na !== null && nb !== null) return na - nb;
  if (na !== null) return -1;
  if (nb !== null) return 1;
  if (typeof a === 'boolean' && typeof b === 'boolean') return (a ? 1 : 0) - (b ? 1 : 0);
  if (typeof a === 'boolean') return 1;
  if (typeof b === 'boolean') return -1;
  return String(a).toLowerCase().localeCompare(String(b).toLowerCase());
}

function canonicalValueKey(v: EvalValue): string {
  if (v === null || v === '') return 'blank:';
  if (isErrorValue(v)) return `err:${v.error}`;
  if (typeof v === 'boolean') return `bool:${v ? '1' : '0'}`;
  if (typeof v === 'number') return `num:${Object.is(v, -0) ? 0 : v}`;
  return `str:${v.toLowerCase()}`;
}

function transposeMatrix(m: EvalMatrix): EvalMatrix {
  const rows = m.length;
  const cols = m[0]?.length ?? 0;
  if (rows === 0 || cols === 0) return scalarMatrix(null);
  const out: EvalMatrix = [];
  for (let c = 0; c < cols; c++) {
    const row: EvalValue[] = [];
    for (let r = 0; r < rows; r++) {
      row.push(m[r][c]);
    }
    out.push(row);
  }
  return out;
}

function valuesEqualLoose(a: EvalValue, b: EvalValue): boolean {
  if (isErrorValue(a) || isErrorValue(b)) return false;
  return compareValues(a, b) === 0;
}

function compileExcelWildcard(pattern: string, anchored: boolean): RegExp {
  let src = anchored ? '^' : '';
  for (let i = 0; i < pattern.length; i++) {
    const ch = pattern[i];
    if (ch === '~' && i + 1 < pattern.length) {
      const next = pattern[++i];
      src += next.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    } else if (ch === '*') {
      src += '[\\s\\S]*';
    } else if (ch === '?') {
      src += '[\\s\\S]';
    } else {
      src += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    }
  }
  if (anchored) src += '$';
  return new RegExp(src, 'i');
}

function callFunction(name: string, rawArgs: EvalMatrix[]): EvalMatrix {
  switch (name) {
    // --- Aggregate Functions (collapse matrices to scalars) ---
    case 'SUM': {
      let total = 0;
      for (const v of flattenArgs(rawArgs)) {
        if (isErrorValue(v)) return scalarMatrix(v);
        const n = toNumberStrictOrNull(v);
        if (n !== null) total += n;
      }
      return scalarMatrix(total);
    }
    case 'AVERAGE':
    case 'AVG': {
      let total = 0;
      let count = 0;
      for (const v of flattenArgs(rawArgs)) {
        if (isErrorValue(v)) return scalarMatrix(v);
        const n = toNumberStrictOrNull(v);
        if (n !== null) {
          total += n;
          count++;
        }
      }
      return scalarMatrix(count === 0 ? { error: '#DIV/0!' } : total / count);
    }
    case 'MIN': {
      let min: number | null = null;
      for (const v of flattenArgs(rawArgs)) {
        if (isErrorValue(v)) return scalarMatrix(v);
        const n = toNumberStrictOrNull(v);
        if (n !== null) min = min === null ? n : Math.min(min, n);
      }
      return scalarMatrix(min ?? 0);
    }
    case 'MAX': {
      let max: number | null = null;
      for (const v of flattenArgs(rawArgs)) {
        if (isErrorValue(v)) return scalarMatrix(v);
        const n = toNumberStrictOrNull(v);
        if (n !== null) max = max === null ? n : Math.max(max, n);
      }
      return scalarMatrix(max ?? 0);
    }
    case 'MEDIAN': {
      const nums: number[] = [];
      for (const v of flattenArgs(rawArgs)) {
        if (isErrorValue(v)) return scalarMatrix(v);
        const n = toNumberStrictOrNull(v);
        if (n !== null) nums.push(n);
      }
      if (nums.length === 0) return scalarMatrix({ error: '#NUM!' });
      nums.sort((a, b) => a - b);
      const mid = Math.floor(nums.length / 2);
      return scalarMatrix(nums.length % 2 === 0 ? (nums[mid - 1] + nums[mid]) / 2 : nums[mid]);
    }
    case 'PRODUCT': {
      let prod = 1;
      let found = false;
      for (const v of flattenArgs(rawArgs)) {
        if (isErrorValue(v)) return scalarMatrix(v);
        const n = toNumberStrictOrNull(v);
        if (n !== null) {
          prod *= n;
          found = true;
        }
      }
      return scalarMatrix(found ? prod : 0);
    }
    case 'SUMPRODUCT': {
      if (rawArgs.length === 0) return scalarMatrix(0);
      const r0 = rawArgs[0].length;
      const c0 = rawArgs[0][0]?.length ?? 0;
      if (!rawArgs.every((a) => a.length === r0 && (a[0]?.length ?? 0) === c0)) {
        return scalarMatrix({ error: '#VALUE!' });
      }
      const arrays = rawArgs.map((a) => matrixFlatten(a));
      const len = arrays[0].length;
      let sum = 0;
      for (let idx = 0; idx < len; idx++) {
        let p = 1;
        for (const arr of arrays) {
          const v = arr[idx] ?? 0;
          if (isErrorValue(v)) return scalarMatrix(v);
          const n = toNumberStrictOrNull(v);
          p *= n ?? 0;
        }
        sum += p;
      }
      return scalarMatrix(sum);
    }
    case 'COUNT': {
      let count = 0;
      for (const v of flattenArgs(rawArgs)) {
        if (toNumberStrictOrNull(v) !== null) count++;
      }
      return scalarMatrix(count);
    }
    case 'COUNTA': {
      let count = 0;
      for (const v of flattenArgs(rawArgs)) {
        if (v !== null && v !== '') count++;
      }
      return scalarMatrix(count);
    }
    case 'COUNTIF': {
      if (rawArgs.length < 2) return scalarMatrix({ error: '#VALUE!' });
      const range = matrixFlatten(rawArgs[0]);
      const criteriaArg = rawArgs[1];
      if (isMultiCell(criteriaArg)) {
        return broadcastUnary(criteriaArg, (crit) => {
          let count = 0;
          for (const v of range) {
            if (matchesCriteria(v, crit)) count++;
          }
          return count;
        });
      }
      const criteria = matrixScalar(criteriaArg);
      let count = 0;
      for (const v of range) {
        if (matchesCriteria(v, criteria)) count++;
      }
      return scalarMatrix(count);
    }
    case 'SUMIF': {
      if (rawArgs.length < 2) return scalarMatrix({ error: '#VALUE!' });
      const range = matrixFlatten(rawArgs[0]);
      const sumRange = rawArgs.length >= 3 ? matrixFlatten(rawArgs[2]) : range;
      const criteriaArg = rawArgs[1];
      const computeSum = (crit: EvalValue): EvalValue => {
        let total = 0;
        for (let idx = 0; idx < range.length; idx++) {
          if (matchesCriteria(range[idx], crit)) {
            const val = sumRange[idx] ?? null;
            if (isErrorValue(val)) return val;
            const n = toNumberStrictOrNull(val);
            if (n !== null) total += n;
          }
        }
        return total;
      };
      if (isMultiCell(criteriaArg)) {
        return broadcastUnary(criteriaArg, computeSum);
      }
      return scalarMatrix(computeSum(matrixScalar(criteriaArg)));
    }
    case 'AVERAGEIF': {
      if (rawArgs.length < 2) return scalarMatrix({ error: '#VALUE!' });
      const range = matrixFlatten(rawArgs[0]);
      const avgRange = rawArgs.length >= 3 ? matrixFlatten(rawArgs[2]) : range;
      const criteriaArg = rawArgs[1];
      const computeAvg = (crit: EvalValue): EvalValue => {
        let total = 0;
        let count = 0;
        for (let idx = 0; idx < range.length; idx++) {
          if (matchesCriteria(range[idx], crit)) {
            const val = avgRange[idx] ?? null;
            if (isErrorValue(val)) return val;
            const n = toNumberStrictOrNull(val);
            if (n !== null) {
              total += n;
              count++;
            }
          }
        }
        return count === 0 ? { error: '#DIV/0!' } : total / count;
      };
      if (isMultiCell(criteriaArg)) {
        return broadcastUnary(criteriaArg, computeAvg);
      }
      return scalarMatrix(computeAvg(matrixScalar(criteriaArg)));
    }
    case 'COUNTBLANK': {
      let count = 0;
      for (const v of flattenArgs(rawArgs)) {
        if (v === null || v === '') count++;
      }
      return scalarMatrix(count);
    }
    case 'COUNTIFS': {
      if (rawArgs.length < 2 || rawArgs.length % 2 !== 0) return scalarMatrix({ error: '#VALUE!' });
      const pairRanges: EvalValue[][] = [];
      const criteriaMats: EvalMatrix[] = [];
      for (let i = 0; i < rawArgs.length; i += 2) {
        pairRanges.push(matrixFlatten(rawArgs[i]));
        criteriaMats.push(rawArgs[i + 1]);
      }
      const len = pairRanges[0].length;
      if (!pairRanges.every((r) => r.length === len)) return scalarMatrix({ error: '#VALUE!' });
      const computeCount = (critVals: EvalValue[]): number => {
        let count = 0;
        for (let idx = 0; idx < len; idx++) {
          let ok = true;
          for (let p = 0; p < pairRanges.length; p++) {
            if (!matchesCriteria(pairRanges[p][idx], critVals[p])) {
              ok = false;
              break;
            }
          }
          if (ok) count++;
        }
        return count;
      };
      if (criteriaMats.some(isMultiCell)) {
        return broadcastArgs(criteriaMats, computeCount);
      }
      return scalarMatrix(computeCount(criteriaMats.map(matrixScalar)));
    }
    case 'SUMIFS': {
      if (rawArgs.length < 3 || (rawArgs.length - 1) % 2 !== 0) return scalarMatrix({ error: '#VALUE!' });
      const sumRange = matrixFlatten(rawArgs[0]);
      const pairRanges: EvalValue[][] = [];
      const criteriaMats: EvalMatrix[] = [];
      for (let i = 1; i < rawArgs.length; i += 2) {
        pairRanges.push(matrixFlatten(rawArgs[i]));
        criteriaMats.push(rawArgs[i + 1]);
      }
      const len = sumRange.length;
      if (!pairRanges.every((r) => r.length === len)) return scalarMatrix({ error: '#VALUE!' });
      const computeSumIfs = (critVals: EvalValue[]): EvalValue => {
        let total = 0;
        for (let idx = 0; idx < len; idx++) {
          let ok = true;
          for (let p = 0; p < pairRanges.length; p++) {
            if (!matchesCriteria(pairRanges[p][idx], critVals[p])) {
              ok = false;
              break;
            }
          }
          if (ok) {
            const v = sumRange[idx];
            if (isErrorValue(v)) return v;
            const n = toNumberStrictOrNull(v);
            if (n !== null) total += n;
          }
        }
        return total;
      };
      if (criteriaMats.some(isMultiCell)) {
        return broadcastArgs(criteriaMats, computeSumIfs);
      }
      return scalarMatrix(computeSumIfs(criteriaMats.map(matrixScalar)));
    }
    case 'AVERAGEIFS': {
      if (rawArgs.length < 3 || (rawArgs.length - 1) % 2 !== 0) return scalarMatrix({ error: '#VALUE!' });
      const avgRange = matrixFlatten(rawArgs[0]);
      const pairRanges: EvalValue[][] = [];
      const criteriaMats: EvalMatrix[] = [];
      for (let i = 1; i < rawArgs.length; i += 2) {
        pairRanges.push(matrixFlatten(rawArgs[i]));
        criteriaMats.push(rawArgs[i + 1]);
      }
      const len = avgRange.length;
      if (!pairRanges.every((r) => r.length === len)) return scalarMatrix({ error: '#VALUE!' });
      const computeAvgIfs = (critVals: EvalValue[]): EvalValue => {
        let total = 0;
        let count = 0;
        for (let idx = 0; idx < len; idx++) {
          let ok = true;
          for (let p = 0; p < pairRanges.length; p++) {
            if (!matchesCriteria(pairRanges[p][idx], critVals[p])) {
              ok = false;
              break;
            }
          }
          if (ok) {
            const v = avgRange[idx];
            if (isErrorValue(v)) return v;
            const n = toNumberStrictOrNull(v);
            if (n !== null) {
              total += n;
              count++;
            }
          }
        }
        return count === 0 ? { error: '#DIV/0!' } : total / count;
      };
      if (criteriaMats.some(isMultiCell)) {
        return broadcastArgs(criteriaMats, computeAvgIfs);
      }
      return scalarMatrix(computeAvgIfs(criteriaMats.map(matrixScalar)));
    }
    case 'MINIFS': {
      if (rawArgs.length < 3 || (rawArgs.length - 1) % 2 !== 0) return scalarMatrix({ error: '#VALUE!' });
      const minRange = matrixFlatten(rawArgs[0]);
      const pairRanges: EvalValue[][] = [];
      const criteriaMats: EvalMatrix[] = [];
      for (let i = 1; i < rawArgs.length; i += 2) {
        pairRanges.push(matrixFlatten(rawArgs[i]));
        criteriaMats.push(rawArgs[i + 1]);
      }
      const len = minRange.length;
      if (!pairRanges.every((r) => r.length === len)) return scalarMatrix({ error: '#VALUE!' });
      const computeMinIfs = (critVals: EvalValue[]): EvalValue => {
        let min: number | null = null;
        for (let idx = 0; idx < len; idx++) {
          let ok = true;
          for (let p = 0; p < pairRanges.length; p++) {
            if (!matchesCriteria(pairRanges[p][idx], critVals[p])) {
              ok = false;
              break;
            }
          }
          if (ok) {
            const v = minRange[idx];
            if (isErrorValue(v)) return v;
            const n = toNumberStrictOrNull(v);
            if (n !== null) min = min === null ? n : Math.min(min, n);
          }
        }
        return min ?? 0;
      };
      if (criteriaMats.some(isMultiCell)) {
        return broadcastArgs(criteriaMats, computeMinIfs);
      }
      return scalarMatrix(computeMinIfs(criteriaMats.map(matrixScalar)));
    }
    case 'MAXIFS': {
      if (rawArgs.length < 3 || (rawArgs.length - 1) % 2 !== 0) return scalarMatrix({ error: '#VALUE!' });
      const maxRange = matrixFlatten(rawArgs[0]);
      const pairRanges: EvalValue[][] = [];
      const criteriaMats: EvalMatrix[] = [];
      for (let i = 1; i < rawArgs.length; i += 2) {
        pairRanges.push(matrixFlatten(rawArgs[i]));
        criteriaMats.push(rawArgs[i + 1]);
      }
      const len = maxRange.length;
      if (!pairRanges.every((r) => r.length === len)) return scalarMatrix({ error: '#VALUE!' });
      const computeMaxIfs = (critVals: EvalValue[]): EvalValue => {
        let max: number | null = null;
        for (let idx = 0; idx < len; idx++) {
          let ok = true;
          for (let p = 0; p < pairRanges.length; p++) {
            if (!matchesCriteria(pairRanges[p][idx], critVals[p])) {
              ok = false;
              break;
            }
          }
          if (ok) {
            const v = maxRange[idx];
            if (isErrorValue(v)) return v;
            const n = toNumberStrictOrNull(v);
            if (n !== null) max = max === null ? n : Math.max(max, n);
          }
        }
        return max ?? 0;
      };
      if (criteriaMats.some(isMultiCell)) {
        return broadcastArgs(criteriaMats, computeMaxIfs);
      }
      return scalarMatrix(computeMaxIfs(criteriaMats.map(matrixScalar)));
    }
    case 'SWITCH': {
      if (rawArgs.length < 3) return scalarMatrix({ error: '#VALUE!' });
      const exprMat = rawArgs[0];
      const hasDefault = rawArgs.length % 2 === 0;
      const pairEnd = hasDefault ? rawArgs.length - 1 : rawArgs.length;
      const defaultMat = hasDefault ? rawArgs[rawArgs.length - 1] : scalarMatrix({ error: '#N/A' });

      const evalSwitchSingle = (target: EvalValue): EvalMatrix => {
        if (isErrorValue(target)) return scalarMatrix(target);
        for (let i = 1; i < pairEnd; i += 2) {
          const matchVal = matrixScalar(rawArgs[i]);
          if (valuesEqualLoose(target, matchVal)) {
            return rawArgs[i + 1];
          }
        }
        return defaultMat;
      };

      if (isMultiCell(exprMat)) {
        return broadcastUnary(exprMat, (target) => matrixScalar(evalSwitchSingle(target)));
      }
      return evalSwitchSingle(matrixScalar(exprMat));
    }

    // --- Dynamic Array Functions ---
    case 'SEQUENCE': {
      if (rawArgs.length < 1) return scalarMatrix({ error: '#VALUE!' });
      const rows = Math.trunc(toNumber(matrixScalar(rawArgs[0])));
      const cols = rawArgs.length >= 2 ? Math.trunc(toNumber(matrixScalar(rawArgs[1]))) : 1;
      const start = rawArgs.length >= 3 ? toNumber(matrixScalar(rawArgs[2])) : 1;
      const step = rawArgs.length >= 4 ? toNumber(matrixScalar(rawArgs[3])) : 1;
      if (rows <= 0 || cols <= 0) return scalarMatrix({ error: '#CALC!' });
      if (rows * cols > MAX_ARRAY_CELLS) return scalarMatrix({ error: '#NUM!' });
      const out: EvalMatrix = [];
      let cur = start;
      for (let r = 0; r < rows; r++) {
        const row: EvalValue[] = [];
        for (let c = 0; c < cols; c++) {
          row.push(Math.round(cur * 1e12) / 1e12);
          cur += step;
        }
        out.push(row);
      }
      return out;
    }
    case 'RANDARRAY': {
      const rows = rawArgs.length >= 1 ? Math.trunc(toNumber(matrixScalar(rawArgs[0]))) : 1;
      const cols = rawArgs.length >= 2 ? Math.trunc(toNumber(matrixScalar(rawArgs[1]))) : 1;
      const min = rawArgs.length >= 3 ? toNumber(matrixScalar(rawArgs[2])) : 0;
      const max = rawArgs.length >= 4 ? toNumber(matrixScalar(rawArgs[3])) : 1;
      const whole = rawArgs.length >= 5 ? toBool(matrixScalar(rawArgs[4])) : false;
      if (rows <= 0 || cols <= 0 || min > max) return scalarMatrix({ error: '#NUM!' });
      if (rows * cols > MAX_ARRAY_CELLS) return scalarMatrix({ error: '#NUM!' });
      if (whole && (!Number.isInteger(min) || !Number.isInteger(max))) {
        return scalarMatrix({ error: '#VALUE!' });
      }
      const out: EvalMatrix = [];
      for (let r = 0; r < rows; r++) {
        const row: EvalValue[] = [];
        for (let c = 0; c < cols; c++) {
          if (whole) {
            row.push(Math.floor(Math.random() * (max - min + 1)) + min);
          } else {
            row.push(min + Math.random() * (max - min));
          }
        }
        out.push(row);
      }
      return out;
    }
    case 'FILTER': {
      if (rawArgs.length < 2) return scalarMatrix({ error: '#VALUE!' });
      const arr = rawArgs[0];
      const inc = rawArgs[1];
      const ifEmpty = rawArgs.length >= 3 ? rawArgs[2] : null;
      const ar = arr.length;
      const ac = arr[0]?.length ?? 0;
      const ir = inc.length;
      const ic = inc[0]?.length ?? 0;

      if (ir === ar && ic === 1) {
        const out: EvalMatrix = [];
        for (let r = 0; r < ar; r++) {
          const v = inc[r][0];
          if (isErrorValue(v)) return scalarMatrix(v);
          if (toBool(v)) out.push([...arr[r]]);
        }
        if (out.length === 0) return ifEmpty ?? scalarMatrix({ error: '#CALC!' });
        return out;
      }
      if (ir === 1 && ic === ac) {
        const keepCols: number[] = [];
        for (let c = 0; c < ac; c++) {
          const v = inc[0][c];
          if (isErrorValue(v)) return scalarMatrix(v);
          if (toBool(v)) keepCols.push(c);
        }
        if (keepCols.length === 0) return ifEmpty ?? scalarMatrix({ error: '#CALC!' });
        return arr.map((row) => keepCols.map((c) => row[c]));
      }
      if (ir === 1 && ic === 1) {
        const v = inc[0][0];
        if (isErrorValue(v)) return scalarMatrix(v);
        if (toBool(v)) return arr;
        return ifEmpty ?? scalarMatrix({ error: '#CALC!' });
      }
      return scalarMatrix({ error: '#VALUE!' });
    }
    case 'UNIQUE': {
      if (rawArgs.length < 1) return scalarMatrix({ error: '#VALUE!' });
      const arr = rawArgs[0];
      const byCol = rawArgs.length >= 2 ? toBool(matrixScalar(rawArgs[1])) : false;
      const exactlyOnce = rawArgs.length >= 3 ? toBool(matrixScalar(rawArgs[2])) : false;
      const working = byCol ? transposeMatrix(arr) : arr;
      const counts = new Map<string, number>();
      const keys: string[] = [];
      for (const row of working) {
        const k = row.map(canonicalValueKey).join('\u0001');
        keys.push(k);
        counts.set(k, (counts.get(k) ?? 0) + 1);
      }
      const seen = new Set<string>();
      const out: EvalMatrix = [];
      for (let i = 0; i < working.length; i++) {
        const k = keys[i];
        if (exactlyOnce) {
          if (counts.get(k) === 1) out.push([...working[i]]);
        } else if (!seen.has(k)) {
          seen.add(k);
          out.push([...working[i]]);
        }
      }
      if (out.length === 0) return scalarMatrix({ error: '#CALC!' });
      return byCol ? transposeMatrix(out) : out;
    }
    case 'SORT': {
      if (rawArgs.length < 1) return scalarMatrix({ error: '#VALUE!' });
      const arr = rawArgs[0];
      const sortIdx = rawArgs.length >= 2 ? Math.trunc(toNumber(matrixScalar(rawArgs[1]))) : 1;
      const sortOrder = rawArgs.length >= 3 ? Math.trunc(toNumber(matrixScalar(rawArgs[2]))) : 1;
      const byCol = rawArgs.length >= 4 ? toBool(matrixScalar(rawArgs[3])) : false;
      if (sortOrder !== 1 && sortOrder !== -1) return scalarMatrix({ error: '#VALUE!' });
      const working = (byCol ? transposeMatrix(arr) : arr).map((row) => [...row]);
      const colCount = working[0]?.length ?? 0;
      if (sortIdx < 1 || sortIdx > colCount) return scalarMatrix({ error: '#VALUE!' });
      const idx = sortIdx - 1;
      working.sort((a, b) => {
        const cmp = compareForSort(a[idx], b[idx]);
        // Keep blanks and errors at bottom even when descending
        const aTail = a[idx] === null || a[idx] === '' || isErrorValue(a[idx]);
        const bTail = b[idx] === null || b[idx] === '' || isErrorValue(b[idx]);
        if (aTail || bTail) return cmp;
        return sortOrder === -1 ? -cmp : cmp;
      });
      return byCol ? transposeMatrix(working) : working;
    }
    case 'SORTBY': {
      if (rawArgs.length < 2) return scalarMatrix({ error: '#VALUE!' });
      const arr = rawArgs[0];
      const firstBy = rawArgs[1];
      const byCol = firstBy.length === 1 && firstBy[0].length === (arr[0]?.length ?? 0) && arr.length > 1;
      const working = (byCol ? transposeMatrix(arr) : arr).map((row) => [...row]);
      const count = working.length;

      const criteria: Array<{ keys: EvalValue[]; order: number }> = [];
      let i = 1;
      while (i < rawArgs.length) {
        const byMat = rawArgs[i];
        const flat = byCol ? byMat[0] ?? [] : byMat.map((r) => r[0]);
        if (flat.length !== count) return scalarMatrix({ error: '#VALUE!' });
        let order = 1;
        if (i + 1 < rawArgs.length) {
          const orderArg = rawArgs[i + 1];
          if (!isMultiCell(orderArg)) {
            const ordNum = Math.trunc(toNumber(matrixScalar(orderArg)));
            if (ordNum !== 1 && ordNum !== -1) return scalarMatrix({ error: '#VALUE!' });
            order = ordNum;
            i += 2;
          } else {
            i += 1;
          }
        } else {
          i += 1;
        }
        criteria.push({ keys: flat, order });
      }

      const indices = Array.from({ length: count }, (_, idx) => idx);
      indices.sort((ia, ib) => {
        for (const crit of criteria) {
          const va = crit.keys[ia];
          const vb = crit.keys[ib];
          const cmp = compareForSort(va, vb);
          if (cmp !== 0) {
            const aTail = va === null || va === '' || isErrorValue(va);
            const bTail = vb === null || vb === '' || isErrorValue(vb);
            if (aTail || bTail) return cmp;
            return crit.order === -1 ? -cmp : cmp;
          }
        }
        return ia - ib;
      });
      const sorted = indices.map((idx) => working[idx]);
      return byCol ? transposeMatrix(sorted) : sorted;
    }
    case 'TRANSPOSE': {
      if (rawArgs.length < 1) return scalarMatrix({ error: '#VALUE!' });
      return transposeMatrix(rawArgs[0]);
    }
    case 'TAKE': {
      if (rawArgs.length < 2) return scalarMatrix({ error: '#VALUE!' });
      const arr = rawArgs[0];
      const ar = arr.length;
      const ac = arr[0]?.length ?? 0;
      const rReq = Math.trunc(toNumber(matrixScalar(rawArgs[1])));
      const cReq = rawArgs.length >= 3 ? Math.trunc(toNumber(matrixScalar(rawArgs[2]))) : ac;
      if (rReq === 0 || cReq === 0) return scalarMatrix({ error: '#CALC!' });
      const rStart = rReq > 0 ? 0 : Math.max(0, ar + rReq);
      const rEnd = rReq > 0 ? Math.min(ar, rReq) : ar;
      const cStart = cReq > 0 ? 0 : Math.max(0, ac + cReq);
      const cEnd = cReq > 0 ? Math.min(ac, cReq) : ac;
      return arr.slice(rStart, rEnd).map((row) => row.slice(cStart, cEnd));
    }
    case 'DROP': {
      if (rawArgs.length < 2) return scalarMatrix({ error: '#VALUE!' });
      const arr = rawArgs[0];
      const ar = arr.length;
      const ac = arr[0]?.length ?? 0;
      const rDrop = Math.trunc(toNumber(matrixScalar(rawArgs[1])));
      const cDrop = rawArgs.length >= 3 ? Math.trunc(toNumber(matrixScalar(rawArgs[2]))) : 0;
      const rStart = rDrop > 0 ? Math.min(ar, rDrop) : 0;
      const rEnd = rDrop < 0 ? Math.max(0, ar + rDrop) : ar;
      const cStart = cDrop > 0 ? Math.min(ac, cDrop) : 0;
      const cEnd = cDrop < 0 ? Math.max(0, ac + cDrop) : ac;
      if (rStart >= rEnd || cStart >= cEnd) return scalarMatrix({ error: '#CALC!' });
      return arr.slice(rStart, rEnd).map((row) => row.slice(cStart, cEnd));
    }
    case 'HSTACK': {
      return hstackMatrices(rawArgs);
    }
    case 'VSTACK': {
      return vstackMatrices(rawArgs);
    }
    case 'TOCOL':
    case 'FLATTEN': {
      if (rawArgs.length === 0) return scalarMatrix({ error: '#VALUE!' });
      const ignore =
        name === 'TOCOL' && rawArgs.length >= 2 ? Math.trunc(toNumber(matrixScalar(rawArgs[1]))) : 0;
      const items = name === 'FLATTEN' ? flattenArgs(rawArgs) : matrixFlatten(rawArgs[0]);
      const filtered = items.filter((v) => {
        if ((ignore === 1 || ignore === 3) && (v === null || v === '')) return false;
        if ((ignore === 2 || ignore === 3) && isErrorValue(v)) return false;
        return true;
      });
      if (filtered.length === 0) return scalarMatrix({ error: '#CALC!' });
      return filtered.map((v) => [v]);
    }
    case 'TOROW': {
      if (rawArgs.length === 0) return scalarMatrix({ error: '#VALUE!' });
      const ignore = rawArgs.length >= 2 ? Math.trunc(toNumber(matrixScalar(rawArgs[1]))) : 0;
      const filtered = matrixFlatten(rawArgs[0]).filter((v) => {
        if ((ignore === 1 || ignore === 3) && (v === null || v === '')) return false;
        if ((ignore === 2 || ignore === 3) && isErrorValue(v)) return false;
        return true;
      });
      if (filtered.length === 0) return scalarMatrix({ error: '#CALC!' });
      return [filtered];
    }
    case 'WRAPROWS': {
      if (rawArgs.length < 2) return scalarMatrix({ error: '#VALUE!' });
      const flat = matrixFlatten(rawArgs[0]);
      const wrapCount = Math.trunc(toNumber(matrixScalar(rawArgs[1])));
      const pad = rawArgs.length >= 3 ? matrixScalar(rawArgs[2]) : { error: '#N/A' };
      if (wrapCount < 1) return scalarMatrix({ error: '#VALUE!' });
      const rows = Math.ceil(flat.length / wrapCount);
      const out: EvalMatrix = [];
      for (let r = 0; r < rows; r++) {
        const row: EvalValue[] = [];
        for (let c = 0; c < wrapCount; c++) {
          const idx = r * wrapCount + c;
          row.push(idx < flat.length ? flat[idx] : pad);
        }
        out.push(row);
      }
      return out;
    }
    case 'WRAPCOLS': {
      if (rawArgs.length < 2) return scalarMatrix({ error: '#VALUE!' });
      const flat = matrixFlatten(rawArgs[0]);
      const wrapCount = Math.trunc(toNumber(matrixScalar(rawArgs[1])));
      const pad = rawArgs.length >= 3 ? matrixScalar(rawArgs[2]) : { error: '#N/A' };
      if (wrapCount < 1) return scalarMatrix({ error: '#VALUE!' });
      const cols = Math.ceil(flat.length / wrapCount);
      const out: EvalMatrix = Array.from({ length: wrapCount }, () => Array<EvalValue>(cols).fill(pad));
      for (let i = 0; i < flat.length; i++) {
        out[i % wrapCount][Math.floor(i / wrapCount)] = flat[i];
      }
      return out;
    }
    case 'CHOOSEROWS': {
      if (rawArgs.length < 2) return scalarMatrix({ error: '#VALUE!' });
      const arr = rawArgs[0];
      const ar = arr.length;
      const out: EvalMatrix = [];
      for (let i = 1; i < rawArgs.length; i++) {
        const idxRaw = Math.trunc(toNumber(matrixScalar(rawArgs[i])));
        const idx = idxRaw > 0 ? idxRaw - 1 : idxRaw < 0 ? ar + idxRaw : -1;
        if (idx < 0 || idx >= ar) return scalarMatrix({ error: '#VALUE!' });
        out.push([...arr[idx]]);
      }
      return out;
    }
    case 'CHOOSECOLS': {
      if (rawArgs.length < 2) return scalarMatrix({ error: '#VALUE!' });
      const arr = rawArgs[0];
      const ac = arr[0]?.length ?? 0;
      const colIndices: number[] = [];
      for (let i = 1; i < rawArgs.length; i++) {
        const idxRaw = Math.trunc(toNumber(matrixScalar(rawArgs[i])));
        const idx = idxRaw > 0 ? idxRaw - 1 : idxRaw < 0 ? ac + idxRaw : -1;
        if (idx < 0 || idx >= ac) return scalarMatrix({ error: '#VALUE!' });
        colIndices.push(idx);
      }
      return arr.map((row) => colIndices.map((ci) => row[ci]));
    }
    case 'INDEX': {
      if (rawArgs.length < 2) return scalarMatrix({ error: '#VALUE!' });
      const arr = rawArgs[0];
      const ar = arr.length;
      const ac = arr[0]?.length ?? 0;
      const firstRaw = Math.trunc(toNumber(matrixScalar(rawArgs[1])));
      let rRaw: number;
      let cRaw: number;
      if (rawArgs.length >= 3) {
        rRaw = firstRaw;
        cRaw = Math.trunc(toNumber(matrixScalar(rawArgs[2])));
      } else if (ar === 1 && ac > 1) {
        rRaw = 1;
        cRaw = firstRaw;
      } else {
        rRaw = firstRaw;
        cRaw = ac === 1 ? 1 : 0;
      }
      if (rRaw === 0 && cRaw === 0) return arr;
      if (rRaw === 0) {
        if (cRaw < 1 || cRaw > ac) return scalarMatrix({ error: '#REF!' });
        return arr.map((row) => [row[cRaw - 1]]);
      }
      if (cRaw === 0) {
        if (rRaw < 1 || rRaw > ar) return scalarMatrix({ error: '#REF!' });
        return [[...arr[rRaw - 1]]];
      }
      if (rRaw < 1 || rRaw > ar || cRaw < 1 || cRaw > ac) return scalarMatrix({ error: '#REF!' });
      return scalarMatrix(arr[rRaw - 1][cRaw - 1]);
    }
    case 'XLOOKUP': {
      if (rawArgs.length < 3) return scalarMatrix({ error: '#VALUE!' });
      const lookupValMat = rawArgs[0];
      const lookupArr = rawArgs[1];
      const returnArr = rawArgs[2];
      const ifNotFound = rawArgs.length >= 4 ? rawArgs[3] : scalarMatrix({ error: '#N/A' });

      const byCol = lookupArr.length === 1 && lookupArr[0].length > 1;
      const keys = byCol ? lookupArr[0] : lookupArr.map((r) => r[0]);
      const retCount = byCol ? returnArr[0]?.length ?? 0 : returnArr.length;
      if (keys.length !== retCount) return scalarMatrix({ error: '#VALUE!' });

      const lookupSingle = (lv: EvalValue): EvalMatrix => {
        for (let idx = 0; idx < keys.length; idx++) {
          if (valuesEqualLoose(keys[idx], lv)) {
            if (byCol) {
              return returnArr.map((row) => [row[idx]]);
            }
            return [[...returnArr[idx]]];
          }
        }
        return ifNotFound;
      };

      if (isMultiCell(lookupValMat)) {
        return broadcastUnary(lookupValMat, (lv) => matrixScalar(lookupSingle(lv)));
      }
      return lookupSingle(matrixScalar(lookupValMat));
    }
    case 'XMATCH': {
      if (rawArgs.length < 2) return scalarMatrix({ error: '#VALUE!' });
      const lookupValMat = rawArgs[0];
      const lookupArr = rawArgs[1];
      const matchModeMat = rawArgs.length >= 3 ? rawArgs[2] : scalarMatrix(0);
      const searchModeMat = rawArgs.length >= 4 ? rawArgs[3] : scalarMatrix(1);

      const rows = lookupArr.length;
      const cols = lookupArr[0]?.length ?? 0;
      if (rows > 1 && cols > 1) return scalarMatrix({ error: '#N/A' });
      const list = rows === 1 ? lookupArr[0] : lookupArr.map((r) => r[0]);

      const valueTypeOf = (v: EvalValue): 'number' | 'boolean' | 'string' | 'empty' => {
        if (v === null || v === '' || isErrorValue(v)) return 'empty';
        if (typeof v === 'number') return 'number';
        if (typeof v === 'boolean') return 'boolean';
        return 'string';
      };

      const cmpSameType = (a: EvalValue, b: EvalValue): number => {
        if (typeof a === 'number' && typeof b === 'number') return a - b;
        if (typeof a === 'boolean' && typeof b === 'boolean') return (a ? 1 : 0) - (b ? 1 : 0);
        return String(a).toLowerCase().localeCompare(String(b).toLowerCase());
      };

      const xmatchOne = (lv: EvalValue, mmRaw: EvalValue, smRaw: EvalValue): EvalValue => {
        if (isErrorValue(lv)) return lv;
        if (isErrorValue(mmRaw)) return mmRaw;
        if (isErrorValue(smRaw)) return smRaw;

        const matchMode = Math.trunc(toNumber(mmRaw));
        const searchMode = Math.trunc(toNumber(smRaw));
        if (matchMode !== 0 && matchMode !== -1 && matchMode !== 1 && matchMode !== 2) {
          return { error: '#VALUE!' };
        }
        if (searchMode !== 1 && searchMode !== -1 && searchMode !== 2 && searchMode !== -2) {
          return { error: '#VALUE!' };
        }
        // Binary search modes do not support wildcard mode in Excel
        if (matchMode === 2 && (searchMode === 2 || searchMode === -2)) {
          return { error: '#VALUE!' };
        }

        const n = list.length;
        if (n === 0) return { error: '#N/A' };

        // Wildcard match (mode 2)
        if (matchMode === 2) {
          const pattern = toString(lv);
          const re = compileExcelWildcard(pattern, true);
          if (searchMode === -1) {
            for (let i = n - 1; i >= 0; i--) {
              const cand = list[i];
              if (typeof cand === 'string' && re.test(cand)) return i + 1;
            }
          } else {
            for (let i = 0; i < n; i++) {
              const cand = list[i];
              if (typeof cand === 'string' && re.test(cand)) return i + 1;
            }
          }
          return { error: '#N/A' };
        }

        const findNearestValid = (
          mid: number,
          lo: number,
          hi: number,
          requireType?: 'number' | 'boolean' | 'string' | 'empty',
        ): number => {
          const isValid = (i: number): boolean => {
            const c = list[i];
            if (isErrorValue(c) || c === null || c === '') return false;
            if (requireType !== undefined && valueTypeOf(c) !== requireType) return false;
            return true;
          };
          if (isValid(mid)) return mid;
          for (let offset = 1; mid + offset <= hi || mid - offset >= lo; offset++) {
            if (mid + offset <= hi && isValid(mid + offset)) return mid + offset;
            if (mid - offset >= lo && isValid(mid - offset)) return mid - offset;
          }
          return -1;
        };

        // Exact match (mode 0)
        if (matchMode === 0) {
          if (searchMode === 2 || searchMode === -2) {
            const asc = searchMode === 2;
            const lvType = valueTypeOf(lv);
            let lo = 0;
            let hi = n - 1;
            while (lo <= hi) {
              const mid = (lo + hi) >> 1;
              const probe = findNearestValid(mid, lo, hi);
              if (probe < 0) break;
              const cand = list[probe];
              if (valuesEqualLoose(cand, lv)) return probe + 1;
              const candType = valueTypeOf(cand);
              const cmp =
                candType === lvType ? cmpSameType(cand, lv) : compareValues(cand, lv);
              if (asc ? cmp < 0 : cmp > 0) lo = probe + 1;
              else hi = probe - 1;
            }
            return { error: '#N/A' };
          }
          if (searchMode === -1) {
            for (let i = n - 1; i >= 0; i--) {
              const cand = list[i];
              if (isErrorValue(cand) || cand === null || cand === '') continue;
              if (valuesEqualLoose(cand, lv)) return i + 1;
            }
          } else {
            for (let i = 0; i < n; i++) {
              const cand = list[i];
              if (isErrorValue(cand) || cand === null || cand === '') continue;
              if (valuesEqualLoose(cand, lv)) return i + 1;
            }
          }
          return { error: '#N/A' };
        }

        // Approximate match (mode -1 = exact or next smaller, mode 1 = exact or next larger)
        const lvType = valueTypeOf(lv);
        if (searchMode === 2 || searchMode === -2) {
          const asc = searchMode === 2;
          let lo = 0;
          let hi = n - 1;
          let bestIdx = -1;
          while (lo <= hi) {
            const mid = (lo + hi) >> 1;
            const probe = findNearestValid(mid, lo, hi, lvType);
            if (probe < 0) break;
            const cand = list[probe];
            const cmp = cmpSameType(cand, lv);
            if (cmp === 0) return probe + 1;
            if (matchMode === -1) {
              if (cmp < 0) {
                bestIdx = probe;
                if (asc) lo = probe + 1;
                else hi = probe - 1;
              } else {
                if (asc) hi = probe - 1;
                else lo = probe + 1;
              }
            } else {
              // matchMode === 1 (next larger)
              if (cmp > 0) {
                bestIdx = probe;
                if (asc) hi = probe - 1;
                else lo = probe + 1;
              } else {
                if (asc) lo = probe + 1;
                else hi = probe - 1;
              }
            }
          }
          return bestIdx >= 0 ? bestIdx + 1 : { error: '#N/A' };
        }

        // Linear approximate search (works on unsorted arrays too!)
        let bestIdx = -1;
        let bestVal: EvalValue = null;
        const start = searchMode === -1 ? n - 1 : 0;
        const end = searchMode === -1 ? -1 : n;
        const step = searchMode === -1 ? -1 : 1;
        for (let i = start; i !== end; i += step) {
          const cand = list[i];
          if (isErrorValue(cand) || cand === null || cand === '') continue;
          if (valueTypeOf(cand) !== lvType) continue;
          const cmp = cmpSameType(cand, lv);
          if (cmp === 0) return i + 1;
          if (matchMode === -1 && cmp < 0) {
            if (bestIdx === -1 || cmpSameType(cand, bestVal) > 0) {
              bestIdx = i;
              bestVal = cand;
            }
          } else if (matchMode === 1 && cmp > 0) {
            if (bestIdx === -1 || cmpSameType(cand, bestVal) < 0) {
              bestIdx = i;
              bestVal = cand;
            }
          }
        }
        return bestIdx >= 0 ? bestIdx + 1 : { error: '#N/A' };
      };

      return broadcastArgs([lookupValMat, matchModeMat, searchModeMat], ([lv, mm, sm]) =>
        xmatchOne(lv, mm, sm),
      );
    }

    // --- Math & Utility Functions (broadcast over dynamic arrays) ---
    case 'ROUND': {
      const a = rawArgs[0] ?? scalarMatrix(null);
      const b = rawArgs[1] ?? scalarMatrix(0);
      return broadcastBinary(a, b, (v, dVal) => {
        const val = toNumber(v);
        const digits = Math.trunc(toNumber(dVal));
        const factor = Math.pow(10, digits);
        const rounded = ((val < 0 ? -1 : 1) * Math.round((Math.abs(val) + Number.EPSILON) * factor)) / factor;
        return Object.is(rounded, -0) ? 0 : rounded;
      });
    }
    case 'ROUNDUP': {
      const a = rawArgs[0] ?? scalarMatrix(null);
      const b = rawArgs[1] ?? scalarMatrix(0);
      return broadcastBinary(a, b, (v, dVal) => {
        const val = toNumber(v);
        const digits = Math.trunc(toNumber(dVal));
        const factor = Math.pow(10, digits);
        return (val >= 0 ? Math.ceil(val * factor) : Math.floor(val * factor)) / factor;
      });
    }
    case 'ROUNDDOWN': {
      const a = rawArgs[0] ?? scalarMatrix(null);
      const b = rawArgs[1] ?? scalarMatrix(0);
      return broadcastBinary(a, b, (v, dVal) => {
        const val = toNumber(v);
        const digits = Math.trunc(toNumber(dVal));
        const factor = Math.pow(10, digits);
        return Math.trunc(val * factor) / factor;
      });
    }
    case 'ABS':
      return broadcastUnary(rawArgs[0] ?? scalarMatrix(null), (v) => Math.abs(toNumber(v)));
    case 'SQRT':
      return broadcastUnary(rawArgs[0] ?? scalarMatrix(null), (v) => {
        const n = toNumber(v);
        return n < 0 ? { error: '#NUM!' } : Math.sqrt(n);
      });
    case 'POWER':
      return broadcastBinary(
        rawArgs[0] ?? scalarMatrix(null),
        rawArgs[1] ?? scalarMatrix(1),
        (a, b) => Math.pow(toNumber(a), toNumber(b)),
      );
    case 'MOD':
      return broadcastBinary(
        rawArgs[0] ?? scalarMatrix(null),
        rawArgs[1] ?? scalarMatrix(1),
        (av, bv) => {
          const a = toNumber(av);
          const b = toNumber(bv);
          return b === 0 ? { error: '#DIV/0!' } : a - b * Math.floor(a / b);
        },
      );
    case 'INT':
      return broadcastUnary(rawArgs[0] ?? scalarMatrix(null), (v) => Math.floor(toNumber(v)));
    case 'FLOOR':
      return broadcastBinary(
        rawArgs[0] ?? scalarMatrix(null),
        rawArgs[1] ?? scalarMatrix(1),
        (nv, sv) => {
          const n = toNumber(nv);
          const sig = toNumber(sv);
          return sig === 0 ? { error: '#DIV/0!' } : Math.floor(n / sig) * sig;
        },
      );
    case 'CEIL':
    case 'CEILING':
      return broadcastBinary(
        rawArgs[0] ?? scalarMatrix(null),
        rawArgs[1] ?? scalarMatrix(1),
        (nv, sv) => {
          const n = toNumber(nv);
          const sig = toNumber(sv);
          return sig === 0 ? { error: '#DIV/0!' } : Math.ceil(n / sig) * sig;
        },
      );
    case 'AND':
      return scalarMatrix(
        flattenArgs(rawArgs).every((v) => {
          if (isErrorValue(v)) throw new Error(v.error);
          if (typeof v === 'boolean') return v;
          return toNumber(v) !== 0;
        }),
      );
    case 'OR':
      return scalarMatrix(
        flattenArgs(rawArgs).some((v) => {
          if (isErrorValue(v)) throw new Error(v.error);
          if (typeof v === 'boolean') return v;
          return toNumber(v) !== 0;
        }),
      );
    case 'NOT':
      return broadcastUnary(rawArgs[0] ?? scalarMatrix(null), (v) => {
        if (isErrorValue(v)) return v;
        if (typeof v === 'boolean') return !v;
        return toNumber(v) === 0;
      });
    case 'ISBLANK':
      return broadcastUnary(rawArgs[0] ?? scalarMatrix(null), (v) => v === null || v === '');
    case 'ISNUMBER':
      return broadcastUnary(
        rawArgs[0] ?? scalarMatrix(null),
        (v) => typeof v === 'number' || (typeof v === 'string' && toNumberStrictOrNull(v) !== null),
      );
    case 'CONCAT':
    case 'CONCATENATE':
      return scalarMatrix(flattenArgs(rawArgs).map((v) => toString(v)).join(''));
    case 'HYPERLINK': {
      const urlVal = matrixScalar(rawArgs[0] ?? scalarMatrix(''));
      if (isErrorValue(urlVal)) return scalarMatrix(urlVal);
      const urlStr = toString(urlVal).trim();
      if (!urlStr) return scalarMatrix({ error: '#VALUE!' });
      if (rawArgs.length >= 2) {
        const labelVal = matrixScalar(rawArgs[1]);
        if (isErrorValue(labelVal)) return scalarMatrix(labelVal);
        const labelStr = toString(labelVal);
        return scalarMatrix(labelStr !== '' ? labelStr : urlStr);
      }
      return scalarMatrix(urlStr);
    }
    case 'TEXTJOIN': {
      if (rawArgs.length < 3) return scalarMatrix({ error: '#VALUE!' });
      const delimVals = matrixFlatten(rawArgs[0]);
      for (const dv of delimVals) {
        if (isErrorValue(dv)) return scalarMatrix(dv);
      }
      const delims = delimVals.length > 0 ? delimVals.map((dv) => toString(dv)) : [''];
      const ignoreEmptyRaw = matrixScalar(rawArgs[1]);
      if (isErrorValue(ignoreEmptyRaw)) return scalarMatrix(ignoreEmptyRaw);
      const ignoreEmpty = toBool(ignoreEmptyRaw);

      const items = flattenArgs(rawArgs.slice(2));
      const parts: string[] = [];
      for (const v of items) {
        if (isErrorValue(v)) return scalarMatrix(v);
        if (ignoreEmpty && (v === null || v === '')) continue;
        parts.push(toString(v));
      }

      if (parts.length === 0) return scalarMatrix('');
      if (delims.length === 1) {
        return scalarMatrix(parts.join(delims[0]));
      }
      let out = parts[0];
      for (let i = 1; i < parts.length; i++) {
        out += delims[(i - 1) % delims.length] + parts[i];
      }
      return scalarMatrix(out);
    }
    case 'UPPER':
      return broadcastUnary(rawArgs[0] ?? scalarMatrix(null), (v) => toString(v).toUpperCase());
    case 'LOWER':
      return broadcastUnary(rawArgs[0] ?? scalarMatrix(null), (v) => toString(v).toLowerCase());
    case 'PROPER':
      return broadcastUnary(rawArgs[0] ?? scalarMatrix(null), (v) =>
        toString(v).replace(/\w\S*/g, (t) => t[0].toUpperCase() + t.slice(1).toLowerCase()),
      );
    case 'TRIM':
      return broadcastUnary(rawArgs[0] ?? scalarMatrix(null), (v) =>
        toString(v).trim().replace(/\s+/g, ' '),
      );
    case 'LEN':
      return broadcastUnary(rawArgs[0] ?? scalarMatrix(null), (v) => toString(v).length);
    case 'LEFT':
      return broadcastBinary(
        rawArgs[0] ?? scalarMatrix(''),
        rawArgs[1] ?? scalarMatrix(1),
        (sv, nv) => {
          const s = toString(sv);
          const n = Math.trunc(toNumber(nv));
          if (n < 0) return { error: '#VALUE!' };
          return s.slice(0, n);
        },
      );
    case 'RIGHT':
      return broadcastBinary(
        rawArgs[0] ?? scalarMatrix(''),
        rawArgs[1] ?? scalarMatrix(1),
        (sv, nv) => {
          const s = toString(sv);
          const n = Math.trunc(toNumber(nv));
          if (n < 0) return { error: '#VALUE!' };
          return n === 0 ? '' : s.slice(-n);
        },
      );
    case 'MID':
      return broadcastArgs(
        [
          rawArgs[0] ?? scalarMatrix(''),
          rawArgs[1] ?? scalarMatrix(1),
          rawArgs[2] ?? scalarMatrix(0),
        ],
        ([sv, stv, lv]) => {
          const s = toString(sv);
          const start = Math.trunc(toNumber(stv));
          const len = Math.trunc(toNumber(lv));
          if (start < 1 || len < 0) return { error: '#VALUE!' };
          return s.slice(start - 1, start - 1 + len);
        },
      );
    case 'SEARCH': {
      if (rawArgs.length < 2) return scalarMatrix({ error: '#VALUE!' });
      return broadcastArgs(
        [rawArgs[0], rawArgs[1], rawArgs[2] ?? scalarMatrix(1)],
        ([findVal, withinVal, startVal]) => {
          if (isErrorValue(findVal)) return findVal;
          if (isErrorValue(withinVal)) return withinVal;
          if (isErrorValue(startVal)) return startVal;
          const needle = toString(findVal);
          const haystack = toString(withinVal);
          const startNum = Math.trunc(toNumber(startVal));
          if (startNum < 1 || startNum > haystack.length + 1) return { error: '#VALUE!' };
          if (needle === '') return startNum;
          const slice = haystack.slice(startNum - 1);
          if (!/[*?~]/.test(needle)) {
            const idx = slice.toLowerCase().indexOf(needle.toLowerCase());
            return idx >= 0 ? startNum + idx : { error: '#VALUE!' };
          }
          const re = compileExcelWildcard(needle, false);
          const match = re.exec(slice);
          return match ? startNum + match.index : { error: '#VALUE!' };
        },
      );
    }
    case 'TODAY': {
      const d = new Date();
      return scalarMatrix(
        `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`,
      );
    }
    case 'NOW': {
      const d = new Date();
      return scalarMatrix(
        `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')} ${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}:${String(d.getSeconds()).padStart(2, '0')}`,
      );
    }
    case 'TEXT': {
      if (rawArgs.length < 2) return scalarMatrix({ error: '#VALUE!' });
      return broadcastBinary(rawArgs[0], rawArgs[1], (v, fmt) => {
        if (isErrorValue(v)) return v;
        if (isErrorValue(fmt)) return fmt;
        return formatValueWithTextPattern(v, toString(fmt));
      });
    }
    case 'YEAR':
      return broadcastUnary(rawArgs[0] ?? scalarMatrix(null), (v) => requireDate(v).year);
    case 'MONTH':
      return broadcastUnary(rawArgs[0] ?? scalarMatrix(null), (v) => requireDate(v).month);
    case 'DAY':
      return broadcastUnary(rawArgs[0] ?? scalarMatrix(null), (v) => requireDate(v).day);
    case 'HOUR':
      return broadcastUnary(rawArgs[0] ?? scalarMatrix(null), (v) => requireDate(v).hour);
    case 'MINUTE':
      return broadcastUnary(rawArgs[0] ?? scalarMatrix(null), (v) => requireDate(v).minute);
    case 'SECOND':
      return broadcastUnary(rawArgs[0] ?? scalarMatrix(null), (v) => requireDate(v).second);
    case 'DATE':
      if (rawArgs.length < 3) return scalarMatrix({ error: '#VALUE!' });
      return broadcastArgs([rawArgs[0], rawArgs[1], rawArgs[2]], ([yv, mv, dv]) =>
        makeDateIsoFromParts(toNumber(yv), toNumber(mv), toNumber(dv)),
      );
    case 'TIME':
      if (rawArgs.length < 3) return scalarMatrix({ error: '#VALUE!' });
      return broadcastArgs([rawArgs[0], rawArgs[1], rawArgs[2]], ([hv, mv, sv]) =>
        makeTimeIsoFromParts(toNumber(hv), toNumber(mv), toNumber(sv)),
      );
    case 'DATEVALUE':
      return broadcastUnary(rawArgs[0] ?? scalarMatrix(null), (v) => {
        if (isErrorValue(v)) return v;
        if (typeof v !== 'string') return { error: '#VALUE!' };
        const pd = requireDate(v);
        return Math.floor(parsedDateToSerial(pd));
      });
    case 'TIMEVALUE':
      return broadcastUnary(rawArgs[0] ?? scalarMatrix(null), (v) => {
        if (isErrorValue(v)) return v;
        if (typeof v !== 'string') return { error: '#VALUE!' };
        const pd = requireDate(v);
        const serial = parsedDateToSerial(pd);
        return Math.round((serial - Math.floor(serial)) * 1e10) / 1e10;
      });
    case 'WEEKDAY':
      if (rawArgs.length < 1) return scalarMatrix({ error: '#VALUE!' });
      return broadcastBinary(rawArgs[0], rawArgs[1] ?? scalarMatrix(1), (dv, rt) =>
        computeWeekday(requireDate(dv), toNumber(rt)),
      );
    case 'WEEKNUM':
      if (rawArgs.length < 1) return scalarMatrix({ error: '#VALUE!' });
      return broadcastBinary(rawArgs[0], rawArgs[1] ?? scalarMatrix(1), (dv, rt) =>
        computeWeekNum(requireDate(dv), toNumber(rt)),
      );
    case 'ISOWEEKNUM':
      return broadcastUnary(rawArgs[0] ?? scalarMatrix(null), (dv) =>
        computeIsoWeekNum(requireDate(dv)),
      );
    case 'DAYS':
      if (rawArgs.length < 2) return scalarMatrix({ error: '#VALUE!' });
      return broadcastBinary(rawArgs[0], rawArgs[1], (endV, startV) =>
        parsedDateToUtcDay(requireDate(endV)) - parsedDateToUtcDay(requireDate(startV)),
      );
    case 'DAYS360':
      if (rawArgs.length < 2) return scalarMatrix({ error: '#VALUE!' });
      return broadcastArgs(
        [rawArgs[0], rawArgs[1], rawArgs[2] ?? scalarMatrix(false)],
        ([startV, endV, methodV]) =>
          computeDays360(requireDate(startV), requireDate(endV), toBool(methodV)),
      );
    case 'DATEDIF':
      if (rawArgs.length < 3) return scalarMatrix({ error: '#VALUE!' });
      return broadcastArgs([rawArgs[0], rawArgs[1], rawArgs[2]], ([startV, endV, unitV]) =>
        computeDateDif(requireDate(startV), requireDate(endV), toString(unitV)),
      );
    case 'EDATE':
      if (rawArgs.length < 2) return scalarMatrix({ error: '#VALUE!' });
      return broadcastBinary(rawArgs[0], rawArgs[1], (startV, monthsV) => {
        const res = addMonthsToDate(requireDate(startV), toNumber(monthsV));
        return formatIsoDate(res.year, res.month, res.day);
      });
    case 'EOMONTH':
      if (rawArgs.length < 2) return scalarMatrix({ error: '#VALUE!' });
      return broadcastBinary(rawArgs[0], rawArgs[1], (startV, monthsV) => {
        const res = endOfMonthDate(requireDate(startV), toNumber(monthsV));
        return formatIsoDate(res.year, res.month, res.day);
      });
    case 'WORKDAY': {
      if (rawArgs.length < 2) return scalarMatrix({ error: '#VALUE!' });
      let holidays: Set<number>;
      try {
        holidays = rawArgs.length >= 3 ? buildHolidayDaySet(matrixFlatten(rawArgs[2])) : new Set();
      } catch (err) {
        const msg = err instanceof Error ? err.message : '#VALUE!';
        return scalarMatrix({ error: msg.startsWith('#') ? msg : '#VALUE!' });
      }
      return broadcastBinary(rawArgs[0], rawArgs[1], (startV, daysV) =>
        computeWorkday(requireDate(startV), toNumber(daysV), holidays),
      );
    }
    case 'NETWORKDAYS': {
      if (rawArgs.length < 2) return scalarMatrix({ error: '#VALUE!' });
      let holidays: Set<number>;
      try {
        holidays = rawArgs.length >= 3 ? buildHolidayDaySet(matrixFlatten(rawArgs[2])) : new Set();
      } catch (err) {
        const msg = err instanceof Error ? err.message : '#VALUE!';
        return scalarMatrix({ error: msg.startsWith('#') ? msg : '#VALUE!' });
      }
      return broadcastBinary(rawArgs[0], rawArgs[1], (startV, endV) =>
        computeNetworkdays(requireDate(startV), requireDate(endV), holidays),
      );
    }
    case 'YEARFRAC':
      if (rawArgs.length < 2) return scalarMatrix({ error: '#VALUE!' });
      return broadcastArgs(
        [rawArgs[0], rawArgs[1], rawArgs[2] ?? scalarMatrix(0)],
        ([startV, endV, basisV]) =>
          computeYearFrac(requireDate(startV), requireDate(endV), toNumber(basisV)),
      );
    default:
      return scalarMatrix({ error: '#NAME?' });
  }
}

function parseStaticCell(raw: string, style?: CellStyle): EvalValue {
  const trimmed = raw.trim();
  if (style?.numFormat === 'text') return raw;
  if (trimmed.toUpperCase() === 'TRUE') return true;
  if (trimmed.toUpperCase() === 'FALSE') return false;
  if (
    /^-?\d{1,3}(,\d{3})*(\.\d+)?%?$|^-?\d*(\.\d+)?%?$/.test(trimmed) &&
    trimmed !== '' &&
    trimmed !== '.' &&
    trimmed !== '-' &&
    trimmed !== '%'
  ) {
    if (trimmed.endsWith('%')) {
      const n = Number(trimmed.slice(0, -1).replace(/,/g, ''));
      if (Number.isFinite(n)) return n / 100;
    } else {
      const n = Number(trimmed.replace(/,/g, ''));
      if (Number.isFinite(n)) return n;
    }
  }
  if (/^[$€£]-?\d{1,3}(,\d{3})*(\.\d+)?$|^[$€£]-?\d+(\.\d+)?$/.test(trimmed)) {
    const n = Number(trimmed.slice(1).replace(/,/g, ''));
    if (Number.isFinite(n)) return n;
  }
  return raw;
}

function runEvaluationPass(
  sheet: SheetData,
  seededSpillOwners: Record<string, string>,
  workbook?: WorkbookData,
  crossSheetCache?: Map<string, SheetEvalResult>,
  crossSheetVisiting?: Set<string>,
): {
  result: SheetEvalResult;
  readEmptyCells: Set<string>;
} {
  const cache: Record<string, EvalValue> = {};
  const anchorMatrices: Record<string, EvalMatrix> = {};
  const spilledFrom: Record<string, string> = {};
  const spillRanges: Record<string, SpillRangeInfo> = {};
  const spillErrors: Record<string, string> = {};
  const visiting = new Set<string>();
  const evaluatedAnchors = new Set<string>();
  const readEmptyCells = new Set<string>();
  const namedRangeByUpper =
    workbook?.namedRanges && workbook.namedRanges.length > 0
      ? new Map(workbook.namedRanges.map((nr) => [nr.name.toUpperCase(), nr]))
      : null;
  const namedFunctionByUpper =
    workbook?.namedFunctions && workbook.namedFunctions.length > 0
      ? new Map(workbook.namedFunctions.map((nf) => [nf.name.toUpperCase(), nf]))
      : null;

  const cellHasAuthoredValue = (k: string): boolean => {
    const c = sheet.cells[k];
    return !!c && c.raw !== '';
  };

  // Phase 1: populate all static (non-formula) cells
  for (const key of Object.keys(sheet.cells)) {
    const cell = sheet.cells[key];
    if (!cell || cell.raw === '') continue;
    if (!cell.raw.startsWith('=')) {
      cache[key] = parseStaticCell(cell.raw, cell.style);
    }
  }

  const evalCell = (key: string): EvalValue => {
    if (key in cache) return cache[key];
    if (visiting.has(key)) return { error: '#CYCLE!' };

    // If a previous pass showed this empty cell is populated by a spill anchor, resolve the anchor first
    if (!cellHasAuthoredValue(key) && seededSpillOwners[key] && seededSpillOwners[key] !== key) {
      const owner = seededSpillOwners[key];
      if (!evaluatedAnchors.has(owner)) {
        evalCell(owner);
      }
      if (key in cache) return cache[key];
    }

    const cell = sheet.cells[key];
    if (!cell || cell.raw === '') {
      readEmptyCells.add(key);
      cache[key] = null;
      return null;
    }

    const raw = cell.raw;
    if (!raw.startsWith('=')) {
      const v = parseStaticCell(raw, cell.style);
      cache[key] = v;
      return v;
    }

    visiting.add(key);
    evaluatedAnchors.add(key);
    try {
      const tokens = tokenize(raw.slice(1));
      let pos = 0;

      const peek = () => tokens[pos];
      const consume = () => tokens[pos++];
      let lambdaHostCtx: Parameters<typeof evalLambdaCall>[2] | null = null;

      const evalRange = (aRef: string, bRef: string): EvalMatrix => {
        const a = parseCellRef(aRef);
        const b = parseCellRef(bRef);
        if (!a || !b) throw new Error('#REF!');
        const r1 = Math.min(a.row, b.row);
        const r2 = Math.max(a.row, b.row);
        const c1 = Math.min(a.col, b.col);
        const c2 = Math.max(a.col, b.col);
        const mat: EvalMatrix = [];
        for (let r = r1; r <= r2; r++) {
          const row: EvalValue[] = [];
          for (let c = c1; c <= c2; c++) {
            row.push(evalCell(cellKey(r, c)));
          }
          mat.push(row);
        }
        return mat;
      };

      const evalHeaderRowForTable = (targetSheet: SheetData, table: { range: NormalizedRange; hasHeaders: boolean }) => {
        if (!table.hasHeaders) return undefined;
        const headerRow = table.range.minRow;
        const out: Record<string, EvalValue> = {};
        if (targetSheet.id === sheet.id) {
          for (let c = table.range.minCol; c <= table.range.maxCol; c++) {
            const hk = cellKey(headerRow, c);
            const rawCell = targetSheet.cells[hk];
            if (!rawCell || rawCell.raw === '') {
              out[hk] = null;
            } else if (rawCell.raw.startsWith('=')) {
              out[hk] = key === hk ? null : evalCell(hk);
            } else {
              out[hk] = parseStaticCell(rawCell.raw, rawCell.style);
            }
          }
          return out;
        }
        const extRes = getExternalSheetEval(targetSheet);
        if (extRes) return extRes.values;
        return undefined;
      };

      const getExternalSheetEval = (targetSheet: SheetData): SheetEvalResult | null => {
        const cacheMap = crossSheetCache ?? new Map<string, SheetEvalResult>();
        if (cacheMap.has(targetSheet.id)) return cacheMap.get(targetSheet.id)!;
        const visitingSheets = crossSheetVisiting ?? new Set<string>();
        if (visitingSheets.has(targetSheet.id)) {
          throw new Error('#CYCLE!');
        }
        visitingSheets.add(targetSheet.id);
        try {
          const evaluatedExt = evaluateSheetWithSpillsInternal(
            targetSheet,
            workbook,
            cacheMap,
            visitingSheets,
          );
          cacheMap.set(targetSheet.id, evaluatedExt);
          return evaluatedExt;
        } finally {
          visitingSheets.delete(targetSheet.id);
        }
      };

      const evalStructuredRef = (tableName: string, spec: string): EvalMatrix => {
        const selfAnchor = parseCellRef(key);
        const curRow = selfAnchor?.row ?? -1;
        const curCol = selfAnchor?.col ?? -1;
        const resolved = resolveStructuredReference(
          tableName,
          spec,
          sheet,
          workbook,
          curRow,
          sheet.id,
          evalHeaderRowForTable,
          curCol,
        );
        if ('error' in resolved) throw new Error(resolved.error);
        const { range, sheet: targetSheet } = resolved;
        const mat: EvalMatrix = [];

        if (targetSheet.id === sheet.id) {
          for (let r = range.minRow; r <= range.maxRow; r++) {
            const row: EvalValue[] = [];
            for (let c = range.minCol; c <= range.maxCol; c++) {
              row.push(evalCell(cellKey(r, c)));
            }
            mat.push(row);
          }
          return mat;
        }

        const extRes = getExternalSheetEval(targetSheet);
        for (let r = range.minRow; r <= range.maxRow; r++) {
          const row: EvalValue[] = [];
          for (let c = range.minCol; c <= range.maxCol; c++) {
            row.push(extRes?.values[cellKey(r, c)] ?? null);
          }
          mat.push(row);
        }
        return mat;
      };

      const evalNamedRange = (rangeName: string): EvalMatrix => {
        const nr = namedRangeByUpper?.get(rangeName.toUpperCase());
        if (!nr) throw new Error('#NAME?');
        const targetSheet =
          nr.sheetId === sheet.id
            ? sheet
            : workbook?.sheets.find((s) => s.id === nr.sheetId);
        if (!targetSheet) throw new Error('#REF!');
        const maxR = Math.max(0, targetSheet.rowCount - 1);
        const maxC = Math.max(0, targetSheet.colCount - 1);
        const r1 = Math.max(0, Math.min(nr.range.minRow, nr.range.maxRow, maxR));
        const r2 = Math.max(0, Math.min(Math.max(nr.range.minRow, nr.range.maxRow), maxR));
        const c1 = Math.max(0, Math.min(nr.range.minCol, nr.range.maxCol, maxC));
        const c2 = Math.max(0, Math.min(Math.max(nr.range.minCol, nr.range.maxCol), maxC));
        const mat: EvalMatrix = [];

        if (targetSheet.id === sheet.id) {
          for (let r = r1; r <= r2; r++) {
            const row: EvalValue[] = [];
            for (let c = c1; c <= c2; c++) {
              row.push(evalCell(cellKey(r, c)));
            }
            mat.push(row);
          }
          return mat;
        }

        const extRes = getExternalSheetEval(targetSheet);
        for (let r = r1; r <= r2; r++) {
          const row: EvalValue[] = [];
          for (let c = c1; c <= c2; c++) {
            row.push(extRes?.values[cellKey(r, c)] ?? null);
          }
          mat.push(row);
        }
        return mat;
      };

      const evalSpillRef = (refToken: string): EvalMatrix => {
        const parsed = parseCellRef(refToken);
        if (!parsed) throw new Error('#REF!');
        const targetKey = cellKey(parsed.row, parsed.col);
        if (targetKey === key) throw new Error('#CYCLE!');
        if (!evaluatedAnchors.has(targetKey)) {
          evalCell(targetKey);
        }
        if (targetKey in anchorMatrices) {
          return anchorMatrices[targetKey];
        }
        return scalarMatrix(cache[targetKey] ?? null);
      };

      const skipBalancedArg = () => {
        let depth = 0;
        while (peek().type !== 'eof') {
          const t = peek().type;
          if (t === 'lparen' || t === 'lbrace') depth++;
          else if (t === 'rparen' || t === 'rbrace') {
            if (depth === 0) return;
            depth--;
          } else if (t === 'comma' && depth === 0) {
            return;
          }
          consume();
        }
      };

      const parseComparison = (): EvalMatrix => {
        let left = parseConcat();
        while (peek().type === 'op' && ['=', '<>', '<', '>', '<=', '>='].includes(peek().value)) {
          const op = consume().value;
          const right = parseConcat();
          left = broadcastBinary(left, right, (lv, rv) => {
            if (isErrorValue(lv)) return lv;
            if (isErrorValue(rv)) return rv;
            const cmp = compareValues(lv, rv);
            if (op === '=') return cmp === 0;
            if (op === '<>') return cmp !== 0;
            if (op === '<') return cmp < 0;
            if (op === '>') return cmp > 0;
            if (op === '<=') return cmp <= 0;
            return cmp >= 0;
          });
        }
        return left;
      };

      const parseConcat = (): EvalMatrix => {
        let left = parseAddSub();
        while (peek().type === 'op' && peek().value === '&') {
          consume();
          const right = parseAddSub();
          left = broadcastBinary(left, right, (lv, rv) => toString(lv) + toString(rv));
        }
        return left;
      };

      const parseAddSub = (): EvalMatrix => {
        let left = parseMulDiv();
        while (peek().type === 'op' && (peek().value === '+' || peek().value === '-')) {
          const op = consume().value;
          const right = parseMulDiv();
          left = broadcastBinary(left, right, (lv, rv) => addSubScalar(op as '+' | '-', lv, rv));
        }
        return left;
      };

      const parseMulDiv = (): EvalMatrix => {
        let left = parsePower();
        while (peek().type === 'op' && (peek().value === '*' || peek().value === '/')) {
          const op = consume().value;
          const right = parsePower();
          left = broadcastBinary(left, right, (lv, rv) => {
            const a = toNumber(lv);
            const b = toNumber(rv);
            if (op === '/') {
              if (b === 0) return { error: '#DIV/0!' };
              return a / b;
            }
            return a * b;
          });
        }
        return left;
      };

      const parsePower = (): EvalMatrix => {
        let left = parseUnary();
        if (peek().type === 'op' && peek().value === '^') {
          consume();
          const right = parsePower();
          left = broadcastBinary(left, right, (lv, rv) => {
            const p = Math.pow(toNumber(lv), toNumber(rv));
            return Number.isFinite(p) ? p : { error: '#NUM!' };
          });
        }
        return left;
      };

      const parseUnary = (): EvalMatrix => {
        if (peek().type === 'op' && peek().value === '-') {
          consume();
          return broadcastUnary(parseUnary(), (v) => -toNumber(v));
        }
        if (peek().type === 'op' && peek().value === '+') {
          consume();
          return broadcastUnary(parseUnary(), (v) => toNumber(v));
        }
        return parsePostfix();
      };

      const parsePostfix = (): EvalMatrix => {
        let val = parsePrimary();
        while (peek().type === 'percent') {
          consume();
          val = broadcastUnary(val, (v) => toNumber(v) / 100);
        }
        return val;
      };

      const parseArrayLiteral = (): EvalMatrix => {
        consume(); // {
        const rowGroups: EvalMatrix[][] = [];
        let currentGroup: EvalMatrix[] = [];
        if (peek().type !== 'rbrace') {
          while (true) {
            const item = parseComparison();
            currentGroup.push(item);
            if (peek().type === 'comma') {
              consume();
            } else if (peek().type === 'semicolon') {
              consume();
              rowGroups.push(currentGroup);
              currentGroup = [];
            } else {
              break;
            }
          }
          rowGroups.push(currentGroup);
        }
        if (peek().type !== 'rbrace') throw new Error('#ERROR!');
        consume(); // }
        if (rowGroups.length === 0) throw new Error('#VALUE!');
        const stackedRows = rowGroups.map((group) => hstackMatrices(group));
        return vstackMatrices(stackedRows);
      };

      const parsePrimary = (): EvalMatrix => {
        const tok = peek();
        if (tok.type === 'number') {
          consume();
          return scalarMatrix(Number(tok.value));
        }
        if (tok.type === 'string') {
          consume();
          return scalarMatrix(tok.value);
        }
        if (tok.type === 'bool') {
          consume();
          return scalarMatrix(tok.value === 'TRUE');
        }
        if (tok.type === 'lbrace') {
          return parseArrayLiteral();
        }
        if (tok.type === 'ref') {
          consume();
          if (peek().type === 'colon' && tokens[pos + 1]?.type === 'ref') {
            consume(); // :
            const end = consume().value;
            return evalRange(tok.value, end);
          }
          if (peek().type === 'hash') {
            consume(); // #
            return evalSpillRef(tok.value);
          }
          const parsed = parseCellRef(tok.value);
          if (!parsed) throw new Error('#REF!');
          return scalarMatrix(evalCell(cellKey(parsed.row, parsed.col)));
        }
        if (tok.type === 'structref') {
          const spec = consume().value;
          return evalStructuredRef('', spec);
        }
        if (tok.type === 'ident') {
          const identStartPos = pos;
          const name = consume().value;
          if (peek().type === 'structref') {
            const spec = consume().value;
            return evalStructuredRef(name, spec);
          }
          if (peek().type !== 'lparen') {
            if (findTableByName(name, sheet, workbook)) {
              return evalStructuredRef(name, '');
            }
            if (namedRangeByUpper?.has(name.toUpperCase())) {
              return evalNamedRange(name);
            }
            throw new Error('#NAME?');
          }
          if (isLambdaKeyword(name) || namedFunctionByUpper?.has(name)) {
            if (!lambdaHostCtx) {
              lambdaHostCtx = {
                tokenize,
                evalRange,
                evalCellRef: (ref: string) => {
                  const parsedRef = parseCellRef(ref);
                  if (!parsedRef) throw new Error('#REF!');
                  return evalCell(cellKey(parsedRef.row, parsedRef.col));
                },
                evalSpillRef,
                evalStructuredRef,
                evalNamedRange,
                hasTable: (tName: string) => Boolean(findTableByName(tName, sheet, workbook)),
                hasNamedRange: (upperName: string) => Boolean(namedRangeByUpper?.has(upperName)),
                callBuiltin: callFunction,
                isBuiltinFunction: isBuiltinSpreadsheetFunction,
                callPivotBy: evaluatePivotBy,
                isPivotByAggregator,
                namedFunctions: namedFunctionByUpper,
                isErrorValue,
                toNumber,
                toString,
                toBool,
                compareValues,
                addSubScalar,
                broadcastUnary,
                broadcastBinary,
                broadcastArgs,
                hstackMatrices,
                vstackMatrices,
              };
            }
            const { matrix, nextPos } = evalLambdaCall(tokens, identStartPos, lambdaHostCtx);
            pos = nextPos;
            return matrix;
          }
          consume(); // (

          if (name === 'IF') {
            const cond = parseComparison();
            if (!isMultiCell(cond)) {
              const condScalar = matrixScalar(cond);
              const isTrue = isErrorValue(condScalar)
                ? condScalar
                : typeof condScalar === 'boolean'
                  ? condScalar
                  : toNumber(condScalar) !== 0;
              let trueVal: EvalMatrix = scalarMatrix(true);
              let falseVal: EvalMatrix = scalarMatrix(false);
              if (peek().type === 'comma') {
                consume();
                if (isErrorValue(isTrue)) skipBalancedArg();
                else if (isTrue) trueVal = parseComparison();
                else skipBalancedArg();
              }
              if (peek().type === 'comma') {
                consume();
                if (isErrorValue(isTrue)) skipBalancedArg();
                else if (!isTrue) falseVal = parseComparison();
                else skipBalancedArg();
              }
              if (peek().type !== 'rparen') throw new Error('#ERROR!');
              consume();
              if (isErrorValue(isTrue)) return scalarMatrix(isTrue);
              return isTrue ? trueVal : falseVal;
            }
            // Dynamic-array IF: broadcast across condition & both branches
            let trueVal: EvalMatrix = scalarMatrix(true);
            let falseVal: EvalMatrix = scalarMatrix(false);
            if (peek().type === 'comma') {
              consume();
              trueVal = parseComparison();
            }
            if (peek().type === 'comma') {
              consume();
              falseVal = parseComparison();
            }
            if (peek().type !== 'rparen') throw new Error('#ERROR!');
            consume();
            return broadcastArgs([cond, trueVal, falseVal], ([cv, tv, fv]) => {
              if (isErrorValue(cv)) return cv;
              return toBool(cv) ? tv : fv;
            });
          }

          if (name === 'IFERROR' || name === 'IFNA') {
            const isTargetError = (v: EvalValue) =>
              isErrorValue(v) && (name === 'IFERROR' || v.error === '#N/A');
            let first: EvalMatrix;
            try {
              first = parseComparison();
            } catch (e) {
              first = scalarMatrix({ error: e instanceof Error ? e.message : '#ERROR!' });
            }
            const hasErr = matrixFlatten(first).some(isTargetError);
            let fallback: EvalMatrix = scalarMatrix('');
            if (peek().type === 'comma') {
              consume();
              if (hasErr) {
                fallback = parseComparison();
              } else {
                skipBalancedArg();
              }
            }
            if (peek().type !== 'rparen') throw new Error('#ERROR!');
            consume();
            if (!hasErr) return first;
            return broadcastBinary(first, fallback, (v, fb) => (isTargetError(v) ? fb : v));
          }

          if (name === 'IFS') {
            const pairs: Array<{ cond: EvalMatrix; val: EvalMatrix }> = [];
            let shortCircuitResult: EvalMatrix | null = null;
            let scalarMode = true;

            if (peek().type === 'rparen') {
              consume();
              return scalarMatrix({ error: '#VALUE!' });
            }

            while (peek().type !== 'eof') {
              if (shortCircuitResult !== null && scalarMode) {
                // Skip remaining pairs lazily once a scalar condition matched
                skipBalancedArg();
                if (peek().type === 'comma') {
                  consume();
                  skipBalancedArg();
                } else {
                  throw new Error('#VALUE!');
                }
                if (peek().type === 'comma') {
                  consume();
                  continue;
                }
                break;
              }

              const cond = parseComparison();
              if (peek().type !== 'comma') throw new Error('#VALUE!');
              consume();

              if (isMultiCell(cond)) {
                scalarMode = false;
                const val = parseComparison();
                pairs.push({ cond, val });
              } else if (scalarMode) {
                const cVal = matrixScalar(cond);
                if (isErrorValue(cVal)) {
                  skipBalancedArg();
                  shortCircuitResult = scalarMatrix(cVal);
                } else {
                  let matched = false;
                  try {
                    matched = toBool(cVal);
                  } catch (e) {
                    skipBalancedArg();
                    shortCircuitResult = scalarMatrix({ error: e instanceof Error ? e.message : '#VALUE!' });
                  }
                  if (shortCircuitResult === null) {
                    if (matched) {
                      shortCircuitResult = parseComparison();
                    } else {
                      const valMat = scalarMatrix(null);
                      skipBalancedArg();
                      pairs.push({ cond, val: valMat });
                    }
                  }
                }
              } else {
                const val = parseComparison();
                pairs.push({ cond, val });
              }

              if (peek().type === 'comma') {
                consume();
                continue;
              }
              break;
            }

            if (peek().type !== 'rparen') throw new Error('#ERROR!');
            consume();

            if (scalarMode) {
              return shortCircuitResult ?? scalarMatrix({ error: '#N/A' });
            }

            // Dynamic-array IFS: evaluate element-wise across all pairs
            const allMats: EvalMatrix[] = [];
            for (const p of pairs) {
              allMats.push(p.cond, p.val);
            }
            return broadcastArgs(allMats, (vals) => {
              for (let i = 0; i < vals.length; i += 2) {
                const cv = vals[i];
                if (isErrorValue(cv)) return cv;
                if (toBool(cv)) return vals[i + 1];
              }
              return { error: '#N/A' };
            });
          }

          if (name === 'PIVOTBY') {
            const rawSlots: Array<EvalMatrix | undefined> = [];
            let fnName: string | null = null;
            let fnParseErr: string | null = null;
            let slotIdx = 0;

            if (peek().type !== 'rparen') {
              while (peek().type !== 'eof') {
                const cur = peek();
                if (cur.type === 'comma') {
                  rawSlots.push(undefined);
                  consume();
                  slotIdx++;
                  if (peek().type === 'rparen') {
                    rawSlots.push(undefined);
                    break;
                  }
                  continue;
                }
                if (cur.type === 'rparen') {
                  rawSlots.push(undefined);
                  break;
                }

                if (slotIdx === 3) {
                  // Support eta-lambda bare function identifiers (e.g. SUM, AVERAGE, PERCENTOF)
                  const tok0 = peek();
                  const tok1 = tokens[pos + 1];
                  if (tok0.type === 'ident' && tok1 && (tok1.type === 'comma' || tok1.type === 'rparen')) {
                    const ident = consume().value.toUpperCase();
                    if (isPivotByAggregator(ident)) {
                      fnName = ident;
                    } else {
                      fnParseErr = '#NAME?';
                    }
                    rawSlots.push(undefined);
                  } else {
                    const m = parseComparison();
                    const sc = matrixScalar(m);
                    if (isErrorValue(sc)) {
                      fnParseErr = sc.error;
                    } else if (typeof sc === 'string' && sc.trim() !== '') {
                      const s = sc.trim().toUpperCase();
                      if (isPivotByAggregator(s)) fnName = s;
                      else fnParseErr = '#NAME?';
                    } else {
                      fnParseErr = '#VALUE!';
                    }
                    rawSlots.push(m);
                  }
                } else {
                  rawSlots.push(parseComparison());
                }

                slotIdx++;
                if (peek().type === 'comma') {
                  consume();
                  continue;
                }
                break;
              }
            }

            if (peek().type !== 'rparen') throw new Error('#ERROR!');
            consume();

            if (rawSlots.length < 4) return scalarMatrix({ error: '#VALUE!' });
            if (fnParseErr) return scalarMatrix({ error: fnParseErr });
            if (!fnName) return scalarMatrix({ error: '#VALUE!' });

            return evaluatePivotBy({
              rowFields: rawSlots[0],
              colFields: rawSlots[1],
              values: rawSlots[2],
              fnName,
              fieldHeaders: rawSlots[4],
              rowTotalDepth: rawSlots[5],
              rowSortOrder: rawSlots[6],
              colTotalDepth: rawSlots[7],
              colSortOrder: rawSlots[8],
              filterArray: rawSlots[9],
              relativeTo: rawSlots[10],
            });
          }

          const args: EvalMatrix[] = [];
          if (peek().type !== 'rparen') {
            args.push(parseComparison());
            while (peek().type === 'comma') {
              consume();
              args.push(parseComparison());
            }
          }
          if (peek().type !== 'rparen') throw new Error('#ERROR!');
          consume();
          return callFunction(name, args);
        }
        if (tok.type === 'lparen') {
          consume();
          const val = parseComparison();
          if (peek().type !== 'rparen') throw new Error('#ERROR!');
          consume();
          return val;
        }
        throw new Error('#ERROR!');
      };

      const result = parseComparison();
      if (peek().type !== 'eof') throw new Error('#ERROR!');

      const rows = result.length;
      const cols = result[0]?.length ?? 0;

      if (rows === 1 && cols === 1) {
        const scalar = result[0][0];
        cache[key] = scalar;
        return scalar;
      }

      // Dynamic array spill handling
      const anchor = parseCellRef(key);
      if (!anchor) {
        cache[key] = { error: '#REF!' };
        return cache[key];
      }

      const maxRow = anchor.row + rows - 1;
      const maxCol = anchor.col + cols - 1;

      if (maxRow >= sheet.rowCount || maxCol >= sheet.colCount) {
        const reason = `Spill range (${cellKey(anchor.row, anchor.col)}:${cellKey(maxRow, maxCol)}) extends past the sheet edge (${sheet.rowCount} rows × ${sheet.colCount} cols)`;
        cache[key] = { error: '#SPILL!' };
        spillErrors[key] = reason;
        return cache[key];
      }

      // Check for collisions against non-empty cells or existing spilled ranges
      for (let r = anchor.row; r <= maxRow; r++) {
        for (let c = anchor.col; c <= maxCol; c++) {
          if (r === anchor.row && c === anchor.col) continue;
          const tk = cellKey(r, c);
          if (cellHasAuthoredValue(tk)) {
            cache[key] = { error: '#SPILL!' };
            spillErrors[key] = `Blocked by non-empty cell ${tk}`;
            return cache[key];
          }
          if (spilledFrom[tk] && spilledFrom[tk] !== key) {
            cache[key] = { error: '#SPILL!' };
            spillErrors[key] = `Blocked by spilled array from ${spilledFrom[tk]}`;
            return cache[key];
          }
        }
      }

      // Commit spill range
      anchorMatrices[key] = result;
      spillRanges[key] = {
        anchorKey: key,
        anchorRow: anchor.row,
        anchorCol: anchor.col,
        minRow: anchor.row,
        maxRow,
        minCol: anchor.col,
        maxCol,
        formula: raw,
      };
      for (let dr = 0; dr < rows; dr++) {
        for (let dc = 0; dc < cols; dc++) {
          const tk = cellKey(anchor.row + dr, anchor.col + dc);
          cache[tk] = result[dr][dc];
          if (dr !== 0 || dc !== 0) {
            spilledFrom[tk] = key;
          }
        }
      }
      return result[0][0];
    } catch (err) {
      const msg = err instanceof Error ? err.message : '#ERROR!';
      const errVal = { error: msg.startsWith('#') ? msg : '#ERROR!' };
      cache[key] = errVal;
      return errVal;
    } finally {
      visiting.delete(key);
    }
  };

  for (const key of Object.keys(sheet.cells)) {
    evalCell(key);
  }

  return {
    result: { values: cache, spilledFrom, spillRanges, spillErrors },
    readEmptyCells,
  };
}

function evaluateSheetWithSpillsInternal(
  sheet: SheetData,
  workbook: WorkbookData | undefined,
  crossSheetCache: Map<string, SheetEvalResult>,
  crossSheetVisiting: Set<string>,
): SheetEvalResult {
  let seeded: Record<string, string> = {};
  let latest: SheetEvalResult = {
    values: {},
    spilledFrom: {},
    spillRanges: {},
    spillErrors: {},
  };

  for (let pass = 0; pass < 4; pass++) {
    const { result, readEmptyCells } = runEvaluationPass(
      sheet,
      seeded,
      workbook,
      crossSheetCache,
      crossSheetVisiting,
    );
    latest = result;

    let needsAnotherPass = false;
    for (const k of readEmptyCells) {
      if (result.spilledFrom[k] && seeded[k] !== result.spilledFrom[k]) {
        needsAnotherPass = true;
        break;
      }
    }
    if (!needsAnotherPass) break;
    seeded = { ...seeded, ...result.spilledFrom };
  }

  return latest;
}

export function evaluateSheetWithSpills(
  sheet: SheetData,
  workbook?: WorkbookData,
): SheetEvalResult {
  const crossSheetCache = new Map<string, SheetEvalResult>();
  const crossSheetVisiting = new Set<string>([sheet.id]);
  return evaluateSheetWithSpillsInternal(sheet, workbook, crossSheetCache, crossSheetVisiting);
}

export function evaluateSheet(
  sheet: SheetData,
  workbook?: WorkbookData,
): Record<string, EvalValue> {
  return evaluateSheetWithSpills(sheet, workbook).values;
}

const NUMBER_FORMAT_CACHE = new Map<string, Intl.NumberFormat>();

function getCachedNumberFormatter(minFrac: number, maxFrac: number): Intl.NumberFormat {
  const key = `${minFrac}:${maxFrac}`;
  let fmt = NUMBER_FORMAT_CACHE.get(key);
  if (!fmt) {
    fmt = new Intl.NumberFormat(undefined, {
      minimumFractionDigits: minFrac,
      maximumFractionDigits: maxFrac,
    });
    NUMBER_FORMAT_CACHE.set(key, fmt);
  }
  return fmt;
}

export function formatDisplayValue(val: EvalValue, style?: CellStyle): string {
  if (val === null || val === undefined) return '';
  if (isErrorValue(val)) return val.error;
  if (typeof val === 'boolean') return val ? 'TRUE' : 'FALSE';

  const numFormat = style?.numFormat ?? 'auto';
  if (isTemporalFormat(numFormat)) {
    const pd = parseDateOrTimestamp(val);
    if (pd) return formatDateByStyle(pd, numFormat);
    return typeof val === 'string' ? val : String(val);
  }

  if (typeof val === 'string') return val;

  const dec = style?.decimals;
  const currency = style?.currencySymbol ?? '$';

  if (numFormat === 'currency') {
    const d = dec ?? 2;
    const abs = getCachedNumberFormatter(d, d).format(Math.abs(val));
    return val < 0 ? `-${currency}${abs}` : `${currency}${abs}`;
  }
  if (numFormat === 'percent') {
    const d = dec ?? 1;
    return `${getCachedNumberFormatter(d, d).format(val * 100)}%`;
  }
  if (numFormat === 'integer') {
    return getCachedNumberFormatter(0, 0).format(Math.round(val));
  }
  if (numFormat === 'number') {
    const d = dec ?? 2;
    return getCachedNumberFormatter(d, d).format(val);
  }
  if (numFormat === 'text') {
    return String(val);
  }
  if (dec !== undefined) {
    return getCachedNumberFormatter(dec, dec).format(val);
  }
  // Auto format: avoid ugly floating point artifacts like 0.30000000000000004
  const rounded = Math.round(val * 1e10) / 1e10;
  return String(rounded);
}

// Shift relative cell references inside formulas (used for Fill Handle, Paste, and calculated fields)
export function shiftFormula(formula: string, dRow: number, dCol: number): string {
  if (!formula.startsWith('=')) return formula;
  let out = '=';
  let i = 1;
  const len = formula.length;

  while (i < len) {
    const ch = formula[i];

    // Preserve string literals verbatim
    if (ch === '"') {
      const start = i++;
      while (i < len) {
        if (formula[i] === '"') {
          if (formula[i + 1] === '"') {
            i += 2;
            continue;
          }
          i++;
          break;
        }
        i++;
      }
      out += formula.slice(start, i);
      continue;
    }

    // Preserve nested structured references like [@[Q1]] or Sales[[#All],[A1]] verbatim
    if (ch === '[') {
      const start = i++;
      let depth = 1;
      while (i < len && depth > 0) {
        const c = formula[i];
        if (c === "'" && i + 1 < len && "[]#'@".includes(formula[i + 1])) {
          i += 2;
          continue;
        }
        if (c === '[') depth++;
        else if (c === ']') depth--;
        i++;
      }
      out += formula.slice(start, i);
      continue;
    }

    // Check cell reference token at valid identifier boundary
    const prev = i > 1 ? formula[i - 1] : '';
    const isBoundary = !prev || !/[A-Za-z0-9_.]/.test(prev);
    if (isBoundary && (ch === '$' || /[A-Za-z]/.test(ch))) {
      const rest = formula.slice(i);
      const m = rest.match(/^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,6})(?!\s*\(|[A-Za-z0-9_.])/);
      if (m) {
        const [full, absC, colStr, absR, rowStr] = m;
        const col = colLetterToIndex(colStr);
        const row = parseInt(rowStr, 10) - 1;
        const newCol = absC ? col : col + dCol;
        const newRow = absR ? row : row + dRow;
        if (newCol < 0 || newRow < 0) {
          out += '#REF!';
        } else {
          out += `${absC}${colIndexToLetter(newCol)}${absR}${newRow + 1}`;
        }
        i += full.length;
        continue;
      }
    }

    out += ch;
    i++;
  }

  return out;
}

function rewriteFormulaRefsForAxis(
  formula: string,
  axis: 'row' | 'col',
  targetSheetName: string,
  formulaSheetName: string,
  remapSingle: (idx: number) => number | null,
  remapRange: (start: number, end: number) => [number, number] | null,
): string {
  const targetLower = targetSheetName.toLowerCase();
  const isSameSheet = formulaSheetName.toLowerCase() === targetLower;

  let out = '=';
  let i = 1;
  const len = formula.length;

  while (i < len) {
    const ch = formula[i];

    // Preserve string literals verbatim
    if (ch === '"') {
      const start = i++;
      while (i < len) {
        if (formula[i] === '"') {
          if (formula[i + 1] === '"') {
            i += 2;
            continue;
          }
          i++;
          break;
        }
        i++;
      }
      out += formula.slice(start, i);
      continue;
    }

    // Preserve nested structured references like [@[Q1]] or Sales[[#All],[A1]] verbatim
    if (ch === '[') {
      const start = i++;
      let depth = 1;
      while (i < len && depth > 0) {
        const c = formula[i];
        if (c === "'" && i + 1 < len && "[]#'@".includes(formula[i + 1])) {
          i += 2;
          continue;
        }
        if (c === '[') depth++;
        else if (c === ']') depth--;
        i++;
      }
      out += formula.slice(start, i);
      continue;
    }

    // Check optional sheet prefix + cell/range reference at a valid identifier boundary
    const prev = i > 1 ? formula[i - 1] : '';
    const isBoundary = !prev || !/[A-Za-z0-9_.!#]/.test(prev);
    if (isBoundary && (ch === "'" || ch === '$' || /[A-Za-z0-9_]/.test(ch))) {
      const rest = formula.slice(i);
      let prefixText = '';
      let applies = isSameSheet;

      if (ch === "'") {
        const qp = rest.match(/^'((?:[^']|'')*)'!/);
        if (qp) {
          prefixText = qp[0];
          const unescaped = qp[1].replace(/''/g, "'");
          applies = unescaped.toLowerCase() === targetLower;
        }
      } else {
        const up = rest.match(/^([A-Za-z0-9_][A-Za-z0-9_.]*)!/);
        if (up) {
          prefixText = up[0];
          applies = up[1].toLowerCase() === targetLower;
        }
      }

      const afterPrefix = prefixText ? rest.slice(prefixText.length) : rest;

      if (prefixText || ch === '$' || /[A-Za-z]/.test(ch)) {
        // Try range reference first: A1:B5
        const rm = afterPrefix.match(
          /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,6}):(\$?)([A-Za-z]{1,3})(\$?)(\d{1,6})(?!\s*\(|[A-Za-z0-9_.])/,
        );
        if (rm) {
          const [full, absC1, col1Str, absR1, row1Str, absC2, col2Str, absR2, row2Str] = rm;
          const r1 = parseInt(row1Str, 10) - 1;
          const r2 = parseInt(row2Str, 10) - 1;
          if (r1 >= 0 && r2 >= 0) {
            if (!applies) {
              out += prefixText + full;
            } else if (axis === 'row') {
              const remapped = remapRange(r1, r2);
              out += remapped
                ? `${prefixText}${absC1}${col1Str}${absR1}${remapped[0] + 1}:${absC2}${col2Str}${absR2}${remapped[1] + 1}`
                : '#REF!';
            } else {
              const c1 = colLetterToIndex(col1Str);
              const c2 = colLetterToIndex(col2Str);
              const remapped = remapRange(c1, c2);
              out += remapped
                ? `${prefixText}${absC1}${colIndexToLetter(remapped[0])}${absR1}${r1 + 1}:${absC2}${colIndexToLetter(remapped[1])}${absR2}${r2 + 1}`
                : '#REF!';
            }
            i += prefixText.length + full.length;
            continue;
          }
        }

        // Try single-cell reference: A1 (also preserves trailing spill operator '#')
        const cm = afterPrefix.match(/^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,6})(?!\s*\(|[A-Za-z0-9_.])/);
        if (cm) {
          const [full, absC, colStr, absR, rowStr] = cm;
          const r = parseInt(rowStr, 10) - 1;
          if (r >= 0) {
            if (!applies) {
              out += prefixText + full;
            } else if (axis === 'row') {
              const nr = remapSingle(r);
              out += nr === null ? '#REF!' : `${prefixText}${absC}${colStr}${absR}${nr + 1}`;
            } else {
              const c = colLetterToIndex(colStr);
              const nc = remapSingle(c);
              out +=
                nc === null
                  ? '#REF!'
                  : `${prefixText}${absC}${colIndexToLetter(nc)}${absR}${r + 1}`;
            }
            i += prefixText.length + full.length;
            continue;
          }
        }

        // Sheet prefix followed by non-cell token (e.g. Sheet1!NamedRange): emit prefix verbatim
        if (prefixText) {
          out += prefixText;
          i += prefixText.length;
          continue;
        }
      }
    }

    out += ch;
    i++;
  }

  return out;
}

/**
 * Adjusts cell and range references in a formula when rows or columns are deleted
 * from `targetSheetName`. Unlike `shiftFormula` (Fill Handle / Paste), deletion:
 * - shifts references after deleted indices even when locked with `$`
 * - leaves references before deleted indices unchanged
 * - shrinks ranges when rows/cols inside or at the edge are deleted
 * - replaces references with `#REF!` when all target rows/cols are deleted
 * - scopes unqualified refs to `formulaSheetName === targetSheetName` and
 *   explicit `Sheet!` refs to matching sheet names (preserving other sheets' refs)
 */
export function adjustFormulaForDelete(
  formula: string,
  axis: 'row' | 'col',
  deletedIndices: number[],
  targetSheetName: string,
  formulaSheetName: string,
): string {
  if (!formula.startsWith('=') || deletedIndices.length === 0) return formula;

  const delAsc = Array.from(new Set(deletedIndices)).sort((a, b) => a - b);
  const delSet = new Set(delAsc);

  const countBefore = (idx: number): number => {
    let lo = 0;
    let hi = delAsc.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (delAsc[mid] < idx) lo = mid + 1;
      else hi = mid;
    }
    return lo;
  };

  return rewriteFormulaRefsForAxis(
    formula,
    axis,
    targetSheetName,
    formulaSheetName,
    (idx) => (delSet.has(idx) ? null : idx - countBefore(idx)),
    (start, end) => {
      const lo = Math.min(start, end);
      const hi = Math.max(start, end);
      const deletedInRange = countBefore(hi + 1) - countBefore(lo);
      const surviving = hi - lo + 1 - deletedInRange;
      if (surviving <= 0) return null;
      const newLo = lo - countBefore(lo);
      const newHi = newLo + surviving - 1;
      return start <= end ? [newLo, newHi] : [newHi, newLo];
    },
  );
}

/**
 * Adjusts cell and range references in a formula when `count` rows or columns
 * are inserted before `insertAt` on `targetSheetName`:
 * - shifts references at or after `insertAt` down/right by `count` (even when `$`-locked)
 * - leaves references before `insertAt` unchanged
 * - expands ranges when `insertAt` falls strictly inside the range
 * - scopes unqualified refs to `formulaSheetName === targetSheetName` and
 *   explicit `Sheet!` refs to matching sheet names (preserving other sheets' refs)
 */
export function adjustFormulaForInsert(
  formula: string,
  axis: 'row' | 'col',
  insertAt: number,
  count: number,
  targetSheetName: string,
  formulaSheetName: string,
): string {
  const n = Math.max(0, Math.floor(count));
  if (!formula.startsWith('=') || n === 0) return formula;

  return rewriteFormulaRefsForAxis(
    formula,
    axis,
    targetSheetName,
    formulaSheetName,
    (idx) => (idx >= insertAt ? idx + n : idx),
    (start, end) => {
      const lo = Math.min(start, end);
      const hi = Math.max(start, end);
      let newLo = lo;
      let newHi = hi;
      if (insertAt <= lo) {
        newLo = lo + n;
        newHi = hi + n;
      } else if (insertAt <= hi) {
        newHi = hi + n;
      }
      return start <= end ? [newLo, newHi] : [newHi, newLo];
    },
  );
}

// --- RFC 4180 CSV / TSV Parser & Serializer ---

export function parseDelimited(text: string, delimiter = ','): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let field = '';
  let inQuotes = false;
  let i = 0;
  const clean = text.replace(/^\uFEFF/, '');

  while (i < clean.length) {
    const ch = clean[i];
    if (inQuotes) {
      if (ch === '"') {
        if (clean[i + 1] === '"') {
          field += '"';
          i += 2;
        } else {
          inQuotes = false;
          i++;
        }
      } else {
        field += ch;
        i++;
      }
    } else {
      if (ch === '"') {
        inQuotes = true;
        i++;
      } else if (ch === delimiter) {
        row.push(field);
        field = '';
        i++;
      } else if (ch === '\r') {
        row.push(field);
        rows.push(row);
        row = [];
        field = '';
        i += clean[i + 1] === '\n' ? 2 : 1;
      } else if (ch === '\n') {
        row.push(field);
        rows.push(row);
        row = [];
        field = '';
        i++;
      } else {
        field += ch;
        i++;
      }
    }
  }
  if (field !== '' || row.length > 0) {
    row.push(field);
    rows.push(row);
  }
  return rows;
}

export function serializeDelimited(
  sheet: SheetData,
  delimiter = ',',
  useFormulas = false,
): string {
  const evaluated = useFormulas ? null : evaluateSheet(sheet);
  let maxRow = -1;
  let maxCol = -1;

  for (const key of Object.keys(sheet.cells)) {
    const cell = sheet.cells[key];
    if (!cell || cell.raw === '') continue;
    const ref = parseCellRef(key);
    if (!ref) continue;
    maxRow = Math.max(maxRow, ref.row);
    maxCol = Math.max(maxCol, ref.col);
  }
  if (evaluated) {
    for (const key of Object.keys(evaluated)) {
      const v = evaluated[key];
      if (v === null || v === undefined || v === '') continue;
      const ref = parseCellRef(key);
      if (!ref) continue;
      maxRow = Math.max(maxRow, ref.row);
      maxCol = Math.max(maxCol, ref.col);
    }
  }

  if (maxRow < 0 || maxCol < 0) return '';

  const escapeField = (val: string) => {
    if (val.includes(delimiter) || val.includes('"') || val.includes('\n') || val.includes('\r')) {
      return `"${val.replace(/"/g, '""')}"`;
    }
    return val;
  };

  const lines: string[] = [];
  for (let r = 0; r <= maxRow; r++) {
    const cols: string[] = [];
    for (let c = 0; c <= maxCol; c++) {
      const k = cellKey(r, c);
      if (useFormulas) {
        const cell = sheet.cells[k];
        cols.push(cell && cell.raw !== '' ? escapeField(cell.raw) : '');
      } else {
        const val = evaluated![k] ?? null;
        const text = isErrorValue(val) ? val.error : val === null ? '' : String(val);
        cols.push(escapeField(text));
      }
    }
    lines.push(cols.join(delimiter));
  }
  return lines.join('\r\n');
}

export function createEmptySheet(name = 'Sheet 1'): SheetData {
  return {
    id: `sheet-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
    name,
    rowCount: DEFAULT_ROW_COUNT,
    colCount: DEFAULT_COL_COUNT,
    cells: {},
    colWidths: {},
    rowHeights: {},
    frozenRows: 0,
  };
}

export function createEmptyWorkbook(sheetName = 'Sheet 1'): WorkbookData {
  const sheet = createEmptySheet(sheetName);
  return {
    format: 'ledgergrid',
    version: 1,
    sheets: [sheet],
    activeSheetId: sheet.id,
    updatedAt: new Date().toISOString(),
  };
}

export function rowsToSheet(rows: string[][], name = 'Sheet 1'): SheetData {
  const sheet = createEmptySheet(name);
  let maxCols = DEFAULT_COL_COUNT;
  const maxRows = Math.max(DEFAULT_ROW_COUNT, rows.length + 10);

  rows.forEach((row, r) => {
    if (row.length > maxCols) maxCols = Math.min(row.length + 5, 100);
    row.forEach((val, c) => {
      if (val !== '') {
        sheet.cells[cellKey(r, c)] = { raw: val };
      }
    });
  });

  sheet.rowCount = maxRows;
  sheet.colCount = maxCols;
  return sheet;
}

export function getSelectionStats(
  sheet: SheetData,
  evaluated: Record<string, EvalValue>,
  range: SelectionRange,
): { count: number; numericCount: number; sum: number; avg: number; min: number; max: number } {
  const n = normalizeRange(range);
  let count = 0;
  let numericCount = 0;
  let sum = 0;
  let min = Infinity;
  let max = -Infinity;

  for (let r = n.minRow; r <= n.maxRow; r++) {
    for (let c = n.minCol; c <= n.maxCol; c++) {
      const k = cellKey(r, c);
      const cell = sheet.cells[k];
      const val = evaluated[k];
      const hasRaw = !!cell && cell.raw !== '';
      const hasVal = val !== null && val !== undefined && val !== '';
      if (!hasRaw && !hasVal) continue;
      count++;
      if (typeof val === 'number' && Number.isFinite(val)) {
        numericCount++;
        sum += val;
        min = Math.min(min, val);
        max = Math.max(max, val);
      }
    }
  }
  return {
    count,
    numericCount,
    sum,
    avg: numericCount > 0 ? sum / numericCount : 0,
    min: numericCount > 0 ? min : 0,
    max: numericCount > 0 ? max : 0,
  };
}

export function cloneAddress(a: CellAddress): CellAddress {
  return { row: a.row, col: a.col };
}

export function getUsedBounds(sheet: SheetData): { maxRow: number; maxCol: number } {
  let maxRow = 0;
  let maxCol = 0;
  for (const k of Object.keys(sheet.cells)) {
    const ref = parseCellRef(k);
    if (!ref) continue;
    if (sheet.cells[k]?.raw !== '') {
      maxRow = Math.max(maxRow, ref.row);
      maxCol = Math.max(maxCol, ref.col);
    }
  }
  return { maxRow, maxCol };
}

export const FORMULA_CATALOG = [
  // Dynamic Arrays
  { name: 'FILTER', signature: 'FILTER(A2:C10, C2:C10>100)', desc: 'Dynamic array: rows matching criteria' },
  { name: 'SORT', signature: 'SORT(A2:C10, 2, -1)', desc: 'Dynamic array: sort rows or columns' },
  { name: 'SORTBY', signature: 'SORTBY(A2:B10, B2:B10, -1)', desc: 'Dynamic array: sort by another range' },
  { name: 'UNIQUE', signature: 'UNIQUE(A2:A10)', desc: 'Dynamic array: distinct values' },
  { name: 'PIVOTBY', signature: 'PIVOTBY(A2:A10, B2:B10, C2:C10, SUM)', desc: 'Dynamic array: summarize into a pivot table' },
  { name: 'SEQUENCE', signature: 'SEQUENCE(10, 1, 1, 1)', desc: 'Dynamic array: generate number grid' },
  { name: 'TRANSPOSE', signature: 'TRANSPOSE(A1:C3)', desc: 'Dynamic array: swap rows and columns' },
  { name: 'HSTACK', signature: 'HSTACK(A1:A5, B1:B5)', desc: 'Dynamic array: join side by side' },
  { name: 'VSTACK', signature: 'VSTACK(A1:B3, A6:B8)', desc: 'Dynamic array: stack vertically' },
  { name: 'TAKE', signature: 'TAKE(A1:C10, 5)', desc: 'Dynamic array: first/last N rows or cols' },
  { name: 'DROP', signature: 'DROP(A1:C10, 1)', desc: 'Dynamic array: remove first/last N rows or cols' },
  { name: 'CHOOSECOLS', signature: 'CHOOSECOLS(A1:D10, 1, 3)', desc: 'Dynamic array: pick specific columns' },
  { name: 'CHOOSEROWS', signature: 'CHOOSEROWS(A1:C10, 1, 3)', desc: 'Dynamic array: pick specific rows' },
  { name: 'TOCOL', signature: 'TOCOL(A1:C3, 1)', desc: 'Dynamic array: flatten to one column' },
  { name: 'TOROW', signature: 'TOROW(A1:C3, 1)', desc: 'Dynamic array: flatten to one row' },
  { name: 'WRAPROWS', signature: 'WRAPROWS(A1:A10, 3, "")', desc: 'Dynamic array: wrap vector into rows' },
  { name: 'WRAPCOLS', signature: 'WRAPCOLS(A1:A10, 3, "")', desc: 'Dynamic array: wrap vector into cols' },
  { name: 'RANDARRAY', signature: 'RANDARRAY(5, 2, 1, 100, TRUE)', desc: 'Dynamic array: random number grid' },
  { name: 'INDEX', signature: 'INDEX(A1:C10, 2, 0)', desc: 'Return cell, row, or column from array' },
  { name: 'XMATCH', signature: 'XMATCH("Key", A2:A10)', desc: 'Exact, approximate, wildcard, or reverse position lookup' },
  { name: 'XLOOKUP', signature: 'XLOOKUP("Key", A2:A10, B2:C10)', desc: 'Look up value and return matching row' },
  { name: 'SEARCH', signature: 'SEARCH("pro", A1)', desc: 'Find text position (case-insensitive, wildcards)' },
  // Core Functions
  { name: 'SUM', signature: 'SUM(A1:A10)', desc: 'Adds all numbers in a range' },
  { name: 'AVERAGE', signature: 'AVERAGE(A1:A10)', desc: 'Average of numeric cells' },
  { name: 'COUNT', signature: 'COUNT(A1:A10)', desc: 'Counts cells containing numbers' },
  { name: 'COUNTA', signature: 'COUNTA(A1:A10)', desc: 'Counts non-empty cells' },
  { name: 'MIN', signature: 'MIN(A1:A10)', desc: 'Lowest number in range' },
  { name: 'MAX', signature: 'MAX(A1:A10)', desc: 'Highest number in range' },
  { name: 'MEDIAN', signature: 'MEDIAN(A1:A10)', desc: 'Middle value in range' },
  { name: 'IF', signature: 'IF(A1>0, "Yes", "No")', desc: 'Conditional branch (supports arrays)' },
  { name: 'IFS', signature: 'IFS(A1>=90, "A", A1>=80, "B", TRUE, "C")', desc: 'Checks multiple conditions in order' },
  { name: 'SWITCH', signature: 'SWITCH(A1, "US", "USD", "UK", "GBP", "Other")', desc: 'Matches value against a list of cases' },
  { name: 'IFERROR', signature: 'IFERROR(A1/B1, 0)', desc: 'Fallback when a formula errors' },
  { name: 'IFNA', signature: 'IFNA(XLOOKUP(A1, B1:B9, C1:C9), "Not found")', desc: 'Fallback specifically for #N/A errors' },
  { name: 'SUMIF', signature: 'SUMIF(A1:A10, "Food", B1:B10)', desc: 'Sum cells matching criteria' },
  { name: 'SUMIFS', signature: 'SUMIFS(C2:C10, A2:A10, "Food", B2:B10, ">20")', desc: 'Sum cells matching multiple criteria' },
  { name: 'AVERAGEIF', signature: 'AVERAGEIF(A1:A10, "Food", B1:B10)', desc: 'Average cells matching criteria' },
  { name: 'AVERAGEIFS', signature: 'AVERAGEIFS(C2:C10, A2:A10, "Food", B2:B10, ">20")', desc: 'Average matching multiple criteria' },
  { name: 'COUNTIF', signature: 'COUNTIF(A1:A10, ">100")', desc: 'Count cells matching criteria' },
  { name: 'COUNTIFS', signature: 'COUNTIFS(A2:A10, "Food", B2:B10, ">20")', desc: 'Count rows matching multiple criteria' },
  { name: 'MINIFS', signature: 'MINIFS(C2:C10, A2:A10, "Food")', desc: 'Minimum matching multiple criteria' },
  { name: 'MAXIFS', signature: 'MAXIFS(C2:C10, A2:A10, "Food")', desc: 'Maximum matching multiple criteria' },
  { name: 'COUNTBLANK', signature: 'COUNTBLANK(A1:A10)', desc: 'Counts empty cells in a range' },
  { name: 'ROUND', signature: 'ROUND(A1, 2)', desc: 'Rounds number to decimal places' },
  { name: 'ABS', signature: 'ABS(A1)', desc: 'Absolute value' },
  { name: 'CONCAT', signature: 'CONCAT(A1, " ", B1)', desc: 'Joins text values together' },
  { name: 'TEXTJOIN', signature: 'TEXTJOIN(", ", TRUE, A1:A10)', desc: 'Joins text with delimiter and optional blank skip' },
  { name: 'TEXT', signature: 'TEXT(A1, "mmm d, yyyy")', desc: 'Formats numbers and dates as text' },
  // Date & Time Functions
  { name: 'TODAY', signature: 'TODAY()', desc: 'Current date (YYYY-MM-DD)' },
  { name: 'NOW', signature: 'NOW()', desc: 'Current date and time' },
  { name: 'DATE', signature: 'DATE(2026, 12, 21)', desc: 'Builds a date from year, month, day' },
  { name: 'YEAR', signature: 'YEAR(A1)', desc: 'Extracts 4-digit year from a date' },
  { name: 'MONTH', signature: 'MONTH(A1)', desc: 'Extracts month (1–12) from a date' },
  { name: 'DAY', signature: 'DAY(A1)', desc: 'Extracts day of month (1–31)' },
  { name: 'HOUR', signature: 'HOUR(A1)', desc: 'Extracts hour (0–23) from time' },
  { name: 'MINUTE', signature: 'MINUTE(A1)', desc: 'Extracts minute (0–59) from time' },
  { name: 'SECOND', signature: 'SECOND(A1)', desc: 'Extracts second (0–59) from time' },
  { name: 'TIME', signature: 'TIME(14, 30, 0)', desc: 'Builds a time from hour, min, sec' },
  { name: 'WEEKDAY', signature: 'WEEKDAY(A1, 1)', desc: 'Day of week as a number' },
  { name: 'WEEKNUM', signature: 'WEEKNUM(A1, 1)', desc: 'Week number of the year' },
  { name: 'ISOWEEKNUM', signature: 'ISOWEEKNUM(A1)', desc: 'ISO 8601 week number (1–53)' },
  { name: 'DAYS', signature: 'DAYS(B1, A1)', desc: 'Number of days between two dates' },
  { name: 'DAYS360', signature: 'DAYS360(A1, B1)', desc: 'Days using a 360-day year' },
  { name: 'DATEDIF', signature: 'DATEDIF(A1, B1, "Y")', desc: 'Years, months, or days between dates' },
  { name: 'EDATE', signature: 'EDATE(A1, 3)', desc: 'Date shifted by N months' },
  { name: 'EOMONTH', signature: 'EOMONTH(A1, 0)', desc: 'Last day of month shifted by N months' },
  { name: 'WORKDAY', signature: 'WORKDAY(A1, 10)', desc: 'Date after N business days' },
  { name: 'NETWORKDAYS', signature: 'NETWORKDAYS(A1, B1)', desc: 'Business days between two dates' },
  { name: 'YEARFRAC', signature: 'YEARFRAC(A1, B1)', desc: 'Fraction of a year between dates' },
  { name: 'DATEVALUE', signature: 'DATEVALUE("2026-12-21")', desc: 'Converts date text to serial number' },
  { name: 'TIMEVALUE', signature: 'TIMEVALUE("14:30")', desc: 'Converts time text to day fraction' },
] as const;

const VALID_CF_KINDS = new Set<ConditionalRuleKind>([
  'cell-value',
  'compare-cell',
  'duplicate-values',
  'duplicate-rows',
  'unique-values',
  'color-scale',
  'data-bar',
]);

const VALID_CF_OPERATORS = new Set<ConditionalCellOperator>([
  'gt',
  'gte',
  'lt',
  'lte',
  'eq',
  'neq',
  'between',
  'not_between',
  'contains',
  'not_contains',
  'starts_with',
  'ends_with',
  'is_blank',
  'is_not_blank',
]);

const VALID_CF_COLOR_SCALE_PRESETS = new Set<ConditionalColorScalePreset>([
  'green-yellow-red',
  'red-yellow-green',
  'white-green',
  'white-blue',
  'white-red',
  'blue-white-red',
]);

export function sanitizeConditionalFormats(raw: unknown): ConditionalFormatRule[] | undefined {
  if (!Array.isArray(raw) || raw.length === 0) return undefined;
  const result: ConditionalFormatRule[] = [];
  for (const item of raw) {
    if (!item || typeof item !== 'object') continue;
    const r = item as Record<string, unknown>;
    if (typeof r.id !== 'string' || r.id.length === 0) continue;
    if (typeof r.kind !== 'string' || !VALID_CF_KINDS.has(r.kind as ConditionalRuleKind)) continue;
    const rg = r.range as Record<string, unknown> | undefined;
    if (
      !rg ||
      typeof rg !== 'object' ||
      typeof rg.minRow !== 'number' ||
      !Number.isFinite(rg.minRow) ||
      typeof rg.maxRow !== 'number' ||
      !Number.isFinite(rg.maxRow) ||
      typeof rg.minCol !== 'number' ||
      !Number.isFinite(rg.minCol) ||
      typeof rg.maxCol !== 'number' ||
      !Number.isFinite(rg.maxCol)
    ) {
      continue;
    }
    const r1 = Math.max(0, Math.floor(rg.minRow));
    const r2 = Math.max(0, Math.floor(rg.maxRow));
    const c1 = Math.max(0, Math.floor(rg.minCol));
    const c2 = Math.max(0, Math.floor(rg.maxCol));
    const rule: ConditionalFormatRule = {
      id: r.id,
      ...(typeof r.name === 'string' && r.name.length > 0 ? { name: r.name } : {}),
      enabled: typeof r.enabled === 'boolean' ? r.enabled : true,
      range: {
        minRow: Math.min(r1, r2),
        maxRow: Math.max(r1, r2),
        minCol: Math.min(c1, c2),
        maxCol: Math.max(c1, c2),
      },
      kind: r.kind as ConditionalRuleKind,
    };
    if (
      typeof r.operator === 'string' &&
      VALID_CF_OPERATORS.has(r.operator as ConditionalCellOperator)
    ) {
      rule.operator = r.operator as ConditionalCellOperator;
    }
    if (typeof r.value === 'string') rule.value = r.value;
    if (typeof r.value2 === 'string') rule.value2 = r.value2;
    if (r.refCell && typeof r.refCell === 'object') {
      const rc = r.refCell as Record<string, unknown>;
      if (
        typeof rc.row === 'number' &&
        Number.isFinite(rc.row) &&
        typeof rc.col === 'number' &&
        Number.isFinite(rc.col)
      ) {
        rule.refCell = {
          row: Math.max(0, Math.floor(rc.row)),
          col: Math.max(0, Math.floor(rc.col)),
        };
      }
    }
    if (typeof r.refSheetId === 'string' && r.refSheetId.length > 0) {
      rule.refSheetId = r.refSheetId;
    }
    if (typeof r.refNamedRange === 'string' && r.refNamedRange.length > 0) {
      rule.refNamedRange = r.refNamedRange;
    }
    if (typeof r.refLockRow === 'boolean') rule.refLockRow = r.refLockRow;
    if (typeof r.refLockCol === 'boolean') rule.refLockCol = r.refLockCol;
    if (r.style && typeof r.style === 'object') {
      const st = r.style as Record<string, unknown>;
      const cleanStyle: ConditionalFormatStyle = {};
      if (typeof st.bg === 'string' && st.bg.length > 0) cleanStyle.bg = st.bg;
      if (typeof st.color === 'string' && st.color.length > 0) cleanStyle.color = st.color;
      if (typeof st.bold === 'boolean') cleanStyle.bold = st.bold;
      if (typeof st.italic === 'boolean') cleanStyle.italic = st.italic;
      if (Object.keys(cleanStyle).length > 0) rule.style = cleanStyle;
    }
    if (r.colorScale && typeof r.colorScale === 'object') {
      const cs = r.colorScale as Record<string, unknown>;
      if (
        typeof cs.preset === 'string' &&
        VALID_CF_COLOR_SCALE_PRESETS.has(cs.preset as ConditionalColorScalePreset) &&
        typeof cs.minColor === 'string' &&
        typeof cs.maxColor === 'string'
      ) {
        rule.colorScale = {
          preset: cs.preset as ConditionalColorScalePreset,
          minColor: cs.minColor,
          ...(typeof cs.midColor === 'string' && cs.midColor.length > 0
            ? { midColor: cs.midColor }
            : {}),
          maxColor: cs.maxColor,
        };
      }
    }
    if (r.dataBar && typeof r.dataBar === 'object') {
      const db = r.dataBar as Record<string, unknown>;
      if (typeof db.color === 'string' && db.color.length > 0) {
        rule.dataBar = {
          color: db.color,
          ...(typeof db.negativeColor === 'string' && db.negativeColor.length > 0
            ? { negativeColor: db.negativeColor }
            : {}),
          ...(typeof db.min === 'number' && Number.isFinite(db.min) ? { min: db.min } : {}),
          ...(typeof db.max === 'number' && Number.isFinite(db.max) ? { max: db.max } : {}),
          ...(typeof db.gradient === 'boolean' ? { gradient: db.gradient } : {}),
        };
      }
    }
    result.push(rule);
  }
  return result.length > 0 ? result : undefined;
}

export function parseWorkbookContent(content: string, ext: 'workbook' | 'csv' | 'tsv', sheetName: string): WorkbookData {
  if (ext === 'workbook') {
    const parsed = JSON.parse(content) as Partial<WorkbookData>;
    if (parsed && Array.isArray(parsed.sheets) && parsed.sheets.length > 0) {
      return {
        format: 'ledgergrid',
        version: 1,
        sheets: parsed.sheets.map((s) => ({
          id: s.id || `sheet-${Math.random().toString(36).slice(2, 8)}`,
          name: s.name || 'Sheet 1',
          rowCount: Math.max(DEFAULT_ROW_COUNT, s.rowCount || DEFAULT_ROW_COUNT),
          colCount: Math.max(DEFAULT_COL_COUNT, s.colCount || DEFAULT_COL_COUNT),
          cells: (() => {
            const rawCells = s.cells || {};
            const cleaned: Record<string, CellData> = {};
            for (const [ck, cv] of Object.entries(rawCells)) {
              if (!cv || typeof cv !== 'object') continue;
              if (cv.link !== undefined) {
                const safeLink = sanitizeCellLinkUrl(cv.link);
                if (safeLink) {
                  cleaned[ck] = safeLink === cv.link ? cv : { ...cv, link: safeLink };
                } else {
                  const { link: _dropped, ...rest } = cv;
                  cleaned[ck] = rest;
                }
              } else {
                cleaned[ck] = cv;
              }
            }
            return cleaned;
          })(),
          colWidths: s.colWidths || {},
          rowHeights: s.rowHeights || {},
          frozenRows:
            typeof s.frozenRows === 'number' && Number.isFinite(s.frozenRows)
              ? Math.max(0, Math.floor(s.frozenRows))
              : 0,
          ...(typeof s.frozenCols === 'number' && Number.isFinite(s.frozenCols) && s.frozenCols > 0
            ? { frozenCols: Math.max(0, Math.floor(s.frozenCols)) }
            : {}),
          ...(s.showGridlines === false ? { showGridlines: false } : {}),
          ...(s.showHeaders === false ? { showHeaders: false } : {}),
          ...(s.sqlSource && typeof s.sqlSource.query === 'string' && typeof s.sqlSource.fileName === 'string'
            ? { sqlSource: s.sqlSource }
            : {}),
          ...(() => {
            const comments = sanitizeSheetComments(s.comments);
            return comments ? { comments } : {};
          })(),
          ...(s.autoFilter &&
          s.autoFilter.range &&
          typeof s.autoFilter.range.minRow === 'number' &&
          typeof s.autoFilter.range.maxRow === 'number' &&
          typeof s.autoFilter.range.minCol === 'number' &&
          typeof s.autoFilter.range.maxCol === 'number' &&
          s.autoFilter.columns &&
          typeof s.autoFilter.columns === 'object'
            ? { autoFilter: s.autoFilter }
            : {}),
          ...(Array.isArray(s.charts)
            ? {
                charts: s.charts
                  .filter(
                    (c) =>
                      c &&
                      typeof c.id === 'string' &&
                      typeof c.title === 'string' &&
                      c.range &&
                      typeof c.range.minRow === 'number' &&
                      typeof c.range.maxRow === 'number' &&
                      typeof c.range.minCol === 'number' &&
                      typeof c.range.maxCol === 'number',
                  )
                  .map((c) => {
                    const isValidRange = (r: unknown): boolean =>
                      Boolean(
                        r &&
                          typeof r === 'object' &&
                          typeof (r as { minRow?: unknown }).minRow === 'number' &&
                          typeof (r as { maxRow?: unknown }).maxRow === 'number' &&
                          typeof (r as { minCol?: unknown }).minCol === 'number' &&
                          typeof (r as { maxCol?: unknown }).maxCol === 'number',
                      );
                    let next = c;
                    if (
                      next.xAxisRange !== undefined &&
                      (!next.xAxisRange ||
                        typeof next.xAxisRange !== 'object' ||
                        !isValidRange(next.xAxisRange.range))
                    ) {
                      const { xAxisRange: _omitX, ...rest } = next;
                      void _omitX;
                      next = rest;
                    }
                    if (next.seriesConfigs !== undefined) {
                      if (!Array.isArray(next.seriesConfigs)) {
                        const { seriesConfigs: _omitS, ...rest } = next;
                        void _omitS;
                        next = rest;
                      } else {
                        const cleaned = next.seriesConfigs
                          .filter((sc) => sc && typeof sc === 'object' && typeof sc.id === 'string')
                          .map((sc) => {
                            if (sc.range !== undefined && !isValidRange(sc.range)) {
                              const { range: _omitR, ...restSc } = sc;
                              void _omitR;
                              return restSc;
                            }
                            return sc;
                          });
                        next = { ...next, seriesConfigs: cleaned };
                      }
                    }
                    if (
                      next.yAxisMin !== undefined &&
                      (typeof next.yAxisMin !== 'number' || !Number.isFinite(next.yAxisMin))
                    ) {
                      const { yAxisMin: _omitYMin, ...rest } = next;
                      void _omitYMin;
                      next = rest;
                    }
                    if (
                      next.yAxisMax !== undefined &&
                      (typeof next.yAxisMax !== 'number' || !Number.isFinite(next.yAxisMax))
                    ) {
                      const { yAxisMax: _omitYMax, ...rest } = next;
                      void _omitYMax;
                      next = rest;
                    }
                    if (
                      next.yRightAxisMin !== undefined &&
                      (typeof next.yRightAxisMin !== 'number' || !Number.isFinite(next.yRightAxisMin))
                    ) {
                      const { yRightAxisMin: _omitYRMin, ...rest } = next;
                      void _omitYRMin;
                      next = rest;
                    }
                    if (
                      next.yRightAxisMax !== undefined &&
                      (typeof next.yRightAxisMax !== 'number' || !Number.isFinite(next.yRightAxisMax))
                    ) {
                      const { yRightAxisMax: _omitYRMax, ...rest } = next;
                      void _omitYRMax;
                      next = rest;
                    }
                    const l = next.layout;
                    const validLayout =
                      l &&
                      typeof l.x === 'number' &&
                      Number.isFinite(l.x) &&
                      typeof l.y === 'number' &&
                      Number.isFinite(l.y) &&
                      typeof l.width === 'number' &&
                      Number.isFinite(l.width) &&
                      typeof l.height === 'number' &&
                      Number.isFinite(l.height);
                    if (validLayout || next.layout === undefined) return next;
                    const { layout: _omit, ...rest } = next;
                    void _omit;
                    return rest;
                  }),
              }
            : {}),
          ...(Array.isArray(s.textBoxes) && s.textBoxes.length > 0
            ? {
                textBoxes: s.textBoxes.filter(
                  (tb) =>
                    Boolean(
                      tb &&
                        typeof tb.id === 'string' &&
                        tb.id.trim() &&
                        tb.textBox &&
                        typeof tb.textBox === 'object' &&
                        typeof tb.textBox.text === 'string' &&
                        tb.textBox.format &&
                        typeof tb.textBox.format === 'object' &&
                        tb.layout &&
                        typeof tb.layout.x === 'number' &&
                        Number.isFinite(tb.layout.x) &&
                        typeof tb.layout.y === 'number' &&
                        Number.isFinite(tb.layout.y) &&
                        typeof tb.layout.width === 'number' &&
                        Number.isFinite(tb.layout.width) &&
                        typeof tb.layout.height === 'number' &&
                        Number.isFinite(tb.layout.height),
                    ),
                ),
              }
            : {}),
          ...(Array.isArray(s.merges) && s.merges.length > 0
            ? {
                merges: s.merges.filter(
                  (m) =>
                    m &&
                    typeof m.minRow === 'number' &&
                    typeof m.maxRow === 'number' &&
                    typeof m.minCol === 'number' &&
                    typeof m.maxCol === 'number' &&
                    m.maxRow >= m.minRow &&
                    m.maxCol >= m.minCol &&
                    (m.maxRow > m.minRow || m.maxCol > m.minCol),
                ),
              }
            : {}),
          ...(Array.isArray(s.tables) && s.tables.length > 0
            ? {
                tables: s.tables
                  .filter(
                    (t) =>
                      t &&
                      typeof t.id === 'string' &&
                      typeof t.name === 'string' &&
                      t.name.trim().length > 0 &&
                      t.range &&
                      typeof t.range.minRow === 'number' &&
                      typeof t.range.maxRow === 'number' &&
                      typeof t.range.minCol === 'number' &&
                      typeof t.range.maxCol === 'number' &&
                      t.range.maxRow >= t.range.minRow &&
                      t.range.maxCol >= t.range.minCol,
                  )
                  .map((t) => {
                    const hasValidSql =
                      t.sqlSource &&
                      typeof t.sqlSource.query === 'string' &&
                      typeof t.sqlSource.fileName === 'string';
                    const cleanedDropdowns = cleanColumnDropdownsMap(t.columnDropdowns);
                    const needsSqlStrip = t.sqlSource !== undefined && !hasValidSql;
                    const needsDropdownUpdate =
                      t.columnDropdowns !== undefined &&
                      cleanedDropdowns === undefined;
                    if (!needsSqlStrip && !needsDropdownUpdate && (cleanedDropdowns === t.columnDropdowns)) {
                      return t;
                    }
                    const {
                      sqlSource: _omitSql,
                      columnDropdowns: _omitDd,
                      ...rest
                    } = t;
                    void _omitSql;
                    void _omitDd;
                    return {
                      ...rest,
                      ...(hasValidSql ? { sqlSource: t.sqlSource } : {}),
                      ...(cleanedDropdowns ? { columnDropdowns: cleanedDropdowns } : {}),
                    };
                  }),
              }
            : {}),
          ...(Array.isArray(s.pivots) && s.pivots.length > 0
            ? {
                pivots: s.pivots
                  .filter(
                    (p) =>
                      p &&
                      typeof p.id === 'string' &&
                      typeof p.name === 'string' &&
                      p.source &&
                      (p.source.kind === 'table' || p.source.kind === 'range') &&
                      Array.isArray(p.rows) &&
                      Array.isArray(p.columns) &&
                      Array.isArray(p.filters) &&
                      Array.isArray(p.values),
                  )
                  .map((p) => {
                    const hasValidAnchor =
                      p.anchor &&
                      typeof p.anchor.row === 'number' &&
                      p.anchor.row >= 0 &&
                      typeof p.anchor.col === 'number' &&
                      p.anchor.col >= 0;
                    const sanitizedValues = p.values
                      .filter(
                        (v) =>
                          v &&
                          typeof v.id === 'string' &&
                          typeof v.field === 'string' &&
                          typeof v.agg === 'string',
                      )
                      .map((v) => {
                        if (v.kind === 'calculated') {
                          return {
                            ...v,
                            kind: 'calculated' as const,
                            formula: typeof v.formula === 'string' ? v.formula : '',
                            ...(typeof v.errorFallback === 'string'
                              ? { errorFallback: v.errorFallback }
                              : {}),
                          };
                        }
                        return v;
                      });
                    return {
                      ...p,
                      anchor: hasValidAnchor ? p.anchor : { row: 0, col: 0 },
                      values: sanitizedValues,
                    };
                  }),
              }
            : {}),
          ...(s.dashboard &&
          typeof s.dashboard === 'object' &&
          Array.isArray(s.dashboard.slots)
            ? (() => {
                const isValidLayout = (l: unknown): l is DashboardLayoutMode =>
                  l === '2-vertical' ||
                  l === '2-horizontal' ||
                  l === '2x2' ||
                  l === 'canvas';
                const sanitizeSlot = (slot: unknown) => {
                  if (!slot || typeof slot !== 'object') return null;
                  const rec = slot as Record<string, unknown>;
                  if (
                    rec.kind === 'chart' &&
                    typeof rec.sheetId === 'string' &&
                    typeof rec.chartId === 'string'
                  ) {
                    return slot as NonNullable<SheetData['dashboard']>['slots'][number];
                  }
                  if (
                    rec.kind === 'pivot' &&
                    typeof rec.sheetId === 'string' &&
                    typeof rec.pivotId === 'string'
                  ) {
                    return slot as NonNullable<SheetData['dashboard']>['slots'][number];
                  }
                  if (
                    rec.kind === 'inline-chart' &&
                    typeof rec.id === 'string' &&
                    typeof rec.sourceSheetId === 'string' &&
                    rec.chart &&
                    typeof rec.chart === 'object' &&
                    (rec.chart as Record<string, unknown>).range &&
                    typeof (rec.chart as Record<string, unknown>).range === 'object'
                  ) {
                    return slot as NonNullable<SheetData['dashboard']>['slots'][number];
                  }
                  if (
                    rec.kind === 'inline-pivot' &&
                    typeof rec.id === 'string' &&
                    rec.pivot &&
                    typeof rec.pivot === 'object' &&
                    (rec.pivot as Record<string, unknown>).source &&
                    Array.isArray((rec.pivot as Record<string, unknown>).rows) &&
                    Array.isArray((rec.pivot as Record<string, unknown>).columns) &&
                    Array.isArray((rec.pivot as Record<string, unknown>).filters) &&
                    Array.isArray((rec.pivot as Record<string, unknown>).values)
                  ) {
                    return slot as NonNullable<SheetData['dashboard']>['slots'][number];
                  }
                  if (
                    rec.kind === 'text-box' &&
                    typeof rec.id === 'string' &&
                    rec.textBox &&
                    typeof rec.textBox === 'object' &&
                    typeof (rec.textBox as Record<string, unknown>).text === 'string' &&
                    (rec.textBox as Record<string, unknown>).format &&
                    typeof (rec.textBox as Record<string, unknown>).format === 'object'
                  ) {
                    return slot as NonNullable<SheetData['dashboard']>['slots'][number];
                  }
                  if (
                    rec.kind === 'cell-range' &&
                    typeof rec.id === 'string' &&
                    rec.cellRange &&
                    typeof rec.cellRange === 'object'
                  ) {
                    const cr = rec.cellRange as Record<string, unknown>;
                    const rg = cr.range as Record<string, unknown> | undefined;
                    if (
                      typeof cr.sourceSheetId === 'string' &&
                      rg &&
                      typeof rg === 'object' &&
                      typeof rg.minRow === 'number' &&
                      typeof rg.maxRow === 'number' &&
                      typeof rg.minCol === 'number' &&
                      typeof rg.maxCol === 'number'
                    ) {
                      return slot as NonNullable<SheetData['dashboard']>['slots'][number];
                    }
                  }
                  if (
                    rec.kind === 'kpi' &&
                    typeof rec.id === 'string' &&
                    rec.kpi &&
                    typeof rec.kpi === 'object'
                  ) {
                    const validFns = new Set([
                      'sum',
                      'average',
                      'count',
                      'counta',
                      'min',
                      'max',
                      'median',
                      'first',
                      'last',
                    ]);
                    const validFmts = new Set([
                      'auto',
                      'number',
                      'integer',
                      'currency',
                      'percent',
                      'compact',
                    ]);
                    const isValidMetric = (m: unknown): boolean => {
                      if (!m || typeof m !== 'object') return false;
                      const mr = m as Record<string, unknown>;
                      const rg = mr.range as Record<string, unknown> | undefined;
                      return (
                        typeof mr.sourceSheetId === 'string' &&
                        (mr.sourceKind === 'table' || mr.sourceKind === 'range') &&
                        typeof mr.fn === 'string' &&
                        validFns.has(mr.fn) &&
                        typeof mr.format === 'string' &&
                        validFmts.has(mr.format) &&
                        Boolean(
                          rg &&
                            typeof rg === 'object' &&
                            typeof rg.minRow === 'number' &&
                            typeof rg.maxRow === 'number' &&
                            typeof rg.minCol === 'number' &&
                            typeof rg.maxCol === 'number',
                        )
                      );
                    };
                    const kr = rec.kpi as Record<string, unknown>;
                    if (isValidMetric(kr.metric)) {
                      const sanitizedKpi = {
                        ...kr,
                        title: typeof kr.title === 'string' ? kr.title : 'Key Metric',
                        subtitle: typeof kr.subtitle === 'string' ? kr.subtitle : '',
                        accent:
                          kr.accent === 'emerald' ||
                          kr.accent === 'ocean' ||
                          kr.accent === 'amber' ||
                          kr.accent === 'rose' ||
                          kr.accent === 'slate'
                            ? kr.accent
                            : 'emerald',
                        align: kr.align === 'center' ? 'center' : 'left',
                        submetric: isValidMetric(kr.submetric) ? kr.submetric : null,
                        showSubmetric: Boolean(kr.showSubmetric) && isValidMetric(kr.submetric),
                      };
                      return {
                        kind: 'kpi',
                        id: rec.id,
                        kpi: sanitizedKpi,
                      } as NonNullable<SheetData['dashboard']>['slots'][number];
                    }
                  }
                  return null;
                };

                const parsedInsights = Array.isArray(s.dashboard.insights)
                  ? s.dashboard.insights
                      .filter(
                        (ins): ins is NonNullable<typeof s.dashboard.insights>[number] =>
                          Boolean(
                            ins &&
                              typeof ins === 'object' &&
                              typeof ins.id === 'string' &&
                              typeof ins.name === 'string' &&
                              isValidLayout(ins.layout) &&
                              Array.isArray(ins.slots),
                          ),
                      )
                      .map((ins) => {
                        const cleanPlacements = cloneCanvasPlacements(
                          ins.placements as Record<string, DashboardCanvasPlacement> | undefined,
                        );
                        return {
                          id: ins.id,
                          name: ins.name,
                          layout: ins.layout,
                          slots: ins.slots.map(sanitizeSlot),
                          ...(cleanPlacements ? { placements: cleanPlacements } : {}),
                        };
                      })
                  : undefined;

                const validActiveId =
                  parsedInsights &&
                  parsedInsights.length > 0 &&
                  typeof s.dashboard.activeInsightId === 'string' &&
                  parsedInsights.some((ins) => ins.id === s.dashboard!.activeInsightId)
                    ? s.dashboard.activeInsightId
                    : parsedInsights && parsedInsights.length > 0
                      ? parsedInsights[0].id
                      : undefined;

                const activeParsedInsight = parsedInsights?.find(
                  (ins) => ins.id === validActiveId,
                );
                const resolvedLayout: DashboardLayoutMode | null = isValidLayout(
                  s.dashboard.layout,
                )
                  ? s.dashboard.layout
                  : activeParsedInsight?.layout ?? null;

                if (!resolvedLayout) {
                  return {};
                }

                const cleanTopPlacements = cloneCanvasPlacements(
                  s.dashboard.placements as Record<string, DashboardCanvasPlacement> | undefined,
                );

                const cleanFilters: DashboardTableFilter[] | undefined = Array.isArray(
                  s.dashboard.filters,
                )
                  ? s.dashboard.filters
                      .filter(
                        (f): f is DashboardTableFilter =>
                          Boolean(
                            f &&
                              typeof f === 'object' &&
                              typeof f.tableId === 'string' &&
                              typeof f.tableSheetId === 'string' &&
                              typeof f.tableName === 'string' &&
                              typeof f.field === 'string' &&
                              (f.allowedValues === null ||
                                (Array.isArray(f.allowedValues) &&
                                  f.allowedValues.every((v) => typeof v === 'string'))),
                          ),
                      )
                      .map((f) => ({
                        tableId: f.tableId,
                        tableSheetId: f.tableSheetId,
                        tableName: f.tableName,
                        field: f.field,
                        allowedValues: f.allowedValues ? [...f.allowedValues] : null,
                      }))
                  : undefined;

                return {
                  dashboard: {
                    layout: resolvedLayout,
                    slots: s.dashboard.slots.map(sanitizeSlot),
                    ...(cleanTopPlacements ? { placements: cleanTopPlacements } : {}),
                    ...(parsedInsights && parsedInsights.length > 0
                      ? { insights: parsedInsights, activeInsightId: validActiveId }
                      : {}),
                    ...(cleanFilters && cleanFilters.length > 0
                      ? { filters: cleanFilters }
                      : {}),
                  },
                };
              })()
            : {}),
          ...(() => {
            const conditionalFormats = sanitizeConditionalFormats(s.conditionalFormats);
            return conditionalFormats ? { conditionalFormats } : {};
          })(),
        })),
        activeSheetId: parsed.activeSheetId || parsed.sheets[0].id,
        updatedAt: parsed.updatedAt || new Date().toISOString(),
        ...(() => {
          const dropdowns = sanitizeWorkbookDropdowns(parsed.dropdowns);
          return dropdowns.length > 0 ? { dropdowns } : {};
        })(),
        ...(() => {
          const validSheetIds = new Set(parsed.sheets.map((s) => s.id));
          const namedRanges = sanitizeNamedRanges(parsed.namedRanges, validSheetIds);
          return namedRanges.length > 0 ? { namedRanges } : {};
        })(),
        ...(() => {
          const namedFunctions = sanitizeNamedFunctions(parsed.namedFunctions);
          return namedFunctions.length > 0 ? { namedFunctions } : {};
        })(),
        ...(() => {
          const validSheetIds = new Set(parsed.sheets.map((s) => s.id));
          const customForms = sanitizeCustomForms(parsed.customForms, validSheetIds);
          return customForms.length > 0 ? { customForms } : {};
        })(),
        ...(() => {
          const validSheetIds = new Set(parsed.sheets.map((s) => s.id));
          const protections = sanitizeProtections(parsed.protections, validSheetIds);
          return protections.length > 0 ? { protections } : {};
        })(),
      };
    }
    throw new Error('Invalid FolioSheets workbook format');
  }

  const delim = ext === 'tsv' ? '\t' : ',';
  const rows = parseDelimited(content, delim);
  const sheet = rowsToSheet(rows, sheetName);
  return {
    format: 'ledgergrid',
    version: 1,
    sheets: [sheet],
    activeSheetId: sheet.id,
    updatedAt: new Date().toISOString(),
  };
}

export function serializeWorkbookContent(
  workbook: WorkbookData,
  fileType: 'workbook' | 'csv' | 'tsv',
): string {
  if (fileType === 'workbook') {
    return JSON.stringify(
      { ...workbook, updatedAt: new Date().toISOString() },
      null,
      2,
    );
  }
  const active =
    workbook.sheets.find((s) => s.id === workbook.activeSheetId) || workbook.sheets[0];
  return serializeDelimited(active, fileType === 'tsv' ? '\t' : ',', false);
}

export function buildCellData(
  raw: string,
  existingStyle?: CellStyle,
  existingDropdownId?: string,
  existingLink?: string,
): CellData | undefined {
  const safeLink = existingLink ? sanitizeCellLinkUrl(existingLink) ?? undefined : undefined;
  if (raw === '' && !existingStyle && !existingDropdownId && !safeLink) return undefined;
  return {
    raw,
    ...(existingStyle ? { style: existingStyle } : {}),
    ...(existingDropdownId ? { dropdownId: existingDropdownId } : {}),
    ...(safeLink ? { link: safeLink } : {}),
  };
}
