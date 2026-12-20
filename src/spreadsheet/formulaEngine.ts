import type {
  CellAddress,
  CellData,
  CellStyle,
  EvalValue,
  NormalizedRange,
  SelectionRange,
  SheetData,
  WorkbookData,
} from './types';

export const DEFAULT_ROW_COUNT = 50;
export const DEFAULT_COL_COUNT = 26;
export const DEFAULT_COL_WIDTH = 112;
export const DEFAULT_ROW_HEIGHT = 28;

export function colIndexToLetter(col: number): string {
  let result = '';
  let n = col;
  while (n >= 0) {
    result = String.fromCharCode((n % 26) + 65) + result;
    n = Math.floor(n / 26) - 1;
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
  | 'bool'
  | 'op'
  | 'lparen'
  | 'rparen'
  | 'comma'
  | 'colon'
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
    if (ch === ',') {
      tokens.push({ type: 'comma', value: ',' });
      i++;
      continue;
    }
    if (ch === ':') {
      tokens.push({ type: 'colon', value: ':' });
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

    if (/[A-Za-z_$]/.test(ch)) {
      let ident = '';
      while (i < len && /[A-Za-z0-9_$.]/.test(input[i])) {
        ident += input[i++];
      }
      const upper = ident.toUpperCase();
      if (upper === 'TRUE' || upper === 'FALSE') {
        tokens.push({ type: 'bool', value: upper });
      } else if (parseCellRef(ident) && (i >= len || input[i] !== '(')) {
        tokens.push({ type: 'ref', value: upper });
      } else {
        tokens.push({ type: 'ident', value: upper });
      }
      continue;
    }

    throw new Error('#ERROR!');
  }

  tokens.push({ type: 'eof', value: '' });
  return tokens;
}

type EvalArg = EvalValue | EvalValue[];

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

function toString(v: EvalValue): string {
  if (isErrorValue(v)) throw new Error(v.error);
  if (v === null) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  return String(v);
}

function flattenArgs(args: EvalArg[]): EvalValue[] {
  const out: EvalValue[] = [];
  for (const a of args) {
    if (Array.isArray(a)) out.push(...a);
    else out.push(a);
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

function callFunction(name: string, rawArgs: EvalArg[], lazyIf?: () => EvalValue): EvalValue {
  if (name === 'IF' && lazyIf) return lazyIf();

  switch (name) {
    case 'SUM': {
      let total = 0;
      for (const v of flattenArgs(rawArgs)) {
        if (isErrorValue(v)) return v;
        const n = toNumberStrictOrNull(v);
        if (n !== null) total += n;
      }
      return total;
    }
    case 'AVERAGE':
    case 'AVG': {
      let total = 0;
      let count = 0;
      for (const v of flattenArgs(rawArgs)) {
        if (isErrorValue(v)) return v;
        const n = toNumberStrictOrNull(v);
        if (n !== null) {
          total += n;
          count++;
        }
      }
      return count === 0 ? { error: '#DIV/0!' } : total / count;
    }
    case 'MIN': {
      let min: number | null = null;
      for (const v of flattenArgs(rawArgs)) {
        if (isErrorValue(v)) return v;
        const n = toNumberStrictOrNull(v);
        if (n !== null) min = min === null ? n : Math.min(min, n);
      }
      return min ?? 0;
    }
    case 'MAX': {
      let max: number | null = null;
      for (const v of flattenArgs(rawArgs)) {
        if (isErrorValue(v)) return v;
        const n = toNumberStrictOrNull(v);
        if (n !== null) max = max === null ? n : Math.max(max, n);
      }
      return max ?? 0;
    }
    case 'MEDIAN': {
      const nums: number[] = [];
      for (const v of flattenArgs(rawArgs)) {
        if (isErrorValue(v)) return v;
        const n = toNumberStrictOrNull(v);
        if (n !== null) nums.push(n);
      }
      if (nums.length === 0) return { error: '#NUM!' };
      nums.sort((a, b) => a - b);
      const mid = Math.floor(nums.length / 2);
      return nums.length % 2 === 0 ? (nums[mid - 1] + nums[mid]) / 2 : nums[mid];
    }
    case 'PRODUCT': {
      let prod = 1;
      let found = false;
      for (const v of flattenArgs(rawArgs)) {
        if (isErrorValue(v)) return v;
        const n = toNumberStrictOrNull(v);
        if (n !== null) {
          prod *= n;
          found = true;
        }
      }
      return found ? prod : 0;
    }
    case 'SUMPRODUCT': {
      const arrays = rawArgs.map((a) => (Array.isArray(a) ? a : [a]));
      if (arrays.length === 0) return 0;
      const len = arrays[0].length;
      let sum = 0;
      for (let idx = 0; idx < len; idx++) {
        let p = 1;
        for (const arr of arrays) {
          const v = arr[idx] ?? 0;
          if (isErrorValue(v)) return v;
          const n = toNumberStrictOrNull(v);
          p *= n ?? 0;
        }
        sum += p;
      }
      return sum;
    }
    case 'COUNT': {
      let count = 0;
      for (const v of flattenArgs(rawArgs)) {
        if (toNumberStrictOrNull(v) !== null) count++;
      }
      return count;
    }
    case 'COUNTA': {
      let count = 0;
      for (const v of flattenArgs(rawArgs)) {
        if (v !== null && v !== '') count++;
      }
      return count;
    }
    case 'COUNTIF': {
      if (rawArgs.length < 2) return { error: '#VALUE!' };
      const range = Array.isArray(rawArgs[0]) ? rawArgs[0] : [rawArgs[0]];
      const criteria = Array.isArray(rawArgs[1]) ? rawArgs[1][0] ?? null : rawArgs[1];
      let count = 0;
      for (const v of range) {
        if (matchesCriteria(v, criteria)) count++;
      }
      return count;
    }
    case 'SUMIF': {
      if (rawArgs.length < 2) return { error: '#VALUE!' };
      const range = Array.isArray(rawArgs[0]) ? rawArgs[0] : [rawArgs[0]];
      const criteria = Array.isArray(rawArgs[1]) ? rawArgs[1][0] ?? null : rawArgs[1];
      const sumRange =
        rawArgs.length >= 3
          ? Array.isArray(rawArgs[2])
            ? rawArgs[2]
            : [rawArgs[2]]
          : range;
      let total = 0;
      for (let idx = 0; idx < range.length; idx++) {
        if (matchesCriteria(range[idx], criteria)) {
          const n = toNumberStrictOrNull(sumRange[idx] ?? null);
          if (n !== null) total += n;
        }
      }
      return total;
    }
    case 'AVERAGEIF': {
      if (rawArgs.length < 2) return { error: '#VALUE!' };
      const range = Array.isArray(rawArgs[0]) ? rawArgs[0] : [rawArgs[0]];
      const criteria = Array.isArray(rawArgs[1]) ? rawArgs[1][0] ?? null : rawArgs[1];
      const avgRange =
        rawArgs.length >= 3
          ? Array.isArray(rawArgs[2])
            ? rawArgs[2]
            : [rawArgs[2]]
          : range;
      let total = 0;
      let count = 0;
      for (let idx = 0; idx < range.length; idx++) {
        if (matchesCriteria(range[idx], criteria)) {
          const n = toNumberStrictOrNull(avgRange[idx] ?? null);
          if (n !== null) {
            total += n;
            count++;
          }
        }
      }
      return count === 0 ? { error: '#DIV/0!' } : total / count;
    }
    case 'ROUND': {
      const val = toNumber(singleArg(rawArgs[0]));
      const digits = rawArgs.length >= 2 ? Math.trunc(toNumber(singleArg(rawArgs[1]))) : 0;
      const factor = Math.pow(10, digits);
      return Math.round((val + Number.EPSILON) * factor) / factor;
    }
    case 'ROUNDUP': {
      const val = toNumber(singleArg(rawArgs[0]));
      const digits = rawArgs.length >= 2 ? Math.trunc(toNumber(singleArg(rawArgs[1]))) : 0;
      const factor = Math.pow(10, digits);
      return (val >= 0 ? Math.ceil(val * factor) : Math.floor(val * factor)) / factor;
    }
    case 'ROUNDDOWN': {
      const val = toNumber(singleArg(rawArgs[0]));
      const digits = rawArgs.length >= 2 ? Math.trunc(toNumber(singleArg(rawArgs[1]))) : 0;
      const factor = Math.pow(10, digits);
      return Math.trunc(val * factor) / factor;
    }
    case 'ABS':
      return Math.abs(toNumber(singleArg(rawArgs[0])));
    case 'SQRT': {
      const n = toNumber(singleArg(rawArgs[0]));
      return n < 0 ? { error: '#NUM!' } : Math.sqrt(n);
    }
    case 'POWER':
      return Math.pow(toNumber(singleArg(rawArgs[0])), toNumber(singleArg(rawArgs[1])));
    case 'MOD': {
      const a = toNumber(singleArg(rawArgs[0]));
      const b = toNumber(singleArg(rawArgs[1]));
      return b === 0 ? { error: '#DIV/0!' } : a - b * Math.floor(a / b);
    }
    case 'INT':
      return Math.floor(toNumber(singleArg(rawArgs[0])));
    case 'FLOOR': {
      const n = toNumber(singleArg(rawArgs[0]));
      const sig = rawArgs.length >= 2 ? toNumber(singleArg(rawArgs[1])) : 1;
      return sig === 0 ? { error: '#DIV/0!' } : Math.floor(n / sig) * sig;
    }
    case 'CEIL':
    case 'CEILING': {
      const n = toNumber(singleArg(rawArgs[0]));
      const sig = rawArgs.length >= 2 ? toNumber(singleArg(rawArgs[1])) : 1;
      return sig === 0 ? { error: '#DIV/0!' } : Math.ceil(n / sig) * sig;
    }
    case 'AND':
      return flattenArgs(rawArgs).every((v) => {
        if (isErrorValue(v)) throw new Error(v.error);
        if (typeof v === 'boolean') return v;
        return toNumber(v) !== 0;
      });
    case 'OR':
      return flattenArgs(rawArgs).some((v) => {
        if (isErrorValue(v)) throw new Error(v.error);
        if (typeof v === 'boolean') return v;
        return toNumber(v) !== 0;
      });
    case 'NOT': {
      const v = singleArg(rawArgs[0]);
      if (typeof v === 'boolean') return !v;
      return toNumber(v) === 0;
    }
    case 'ISBLANK': {
      const v = singleArg(rawArgs[0]);
      return v === null || v === '';
    }
    case 'ISNUMBER': {
      const v = singleArg(rawArgs[0]);
      return typeof v === 'number' || (typeof v === 'string' && toNumberStrictOrNull(v) !== null);
    }
    case 'CONCAT':
    case 'CONCATENATE':
      return flattenArgs(rawArgs).map((v) => toString(v)).join('');
    case 'UPPER':
      return toString(singleArg(rawArgs[0])).toUpperCase();
    case 'LOWER':
      return toString(singleArg(rawArgs[0])).toLowerCase();
    case 'PROPER':
      return toString(singleArg(rawArgs[0])).replace(/\w\S*/g, (t) => t[0].toUpperCase() + t.slice(1).toLowerCase());
    case 'TRIM':
      return toString(singleArg(rawArgs[0])).trim().replace(/\s+/g, ' ');
    case 'LEN':
      return toString(singleArg(rawArgs[0])).length;
    case 'LEFT': {
      const s = toString(singleArg(rawArgs[0]));
      const n = rawArgs.length >= 2 ? Math.max(0, Math.trunc(toNumber(singleArg(rawArgs[1])))) : 1;
      return s.slice(0, n);
    }
    case 'RIGHT': {
      const s = toString(singleArg(rawArgs[0]));
      const n = rawArgs.length >= 2 ? Math.max(0, Math.trunc(toNumber(singleArg(rawArgs[1])))) : 1;
      return n === 0 ? '' : s.slice(-n);
    }
    case 'MID': {
      const s = toString(singleArg(rawArgs[0]));
      const start = Math.max(1, Math.trunc(toNumber(singleArg(rawArgs[1]))));
      const len = Math.max(0, Math.trunc(toNumber(singleArg(rawArgs[2]))));
      return s.slice(start - 1, start - 1 + len);
    }
    case 'TODAY': {
      const d = new Date();
      return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
    }
    case 'NOW': {
      const d = new Date();
      return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')} ${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
    }
    default:
      return { error: '#NAME?' };
  }
}

function singleArg(a: EvalArg | undefined): EvalValue {
  if (a === undefined) return null;
  return Array.isArray(a) ? (a[0] ?? null) : a;
}

export function evaluateSheet(sheet: SheetData): Record<string, EvalValue> {
  const cache: Record<string, EvalValue> = {};
  const visiting = new Set<string>();

  const evalCell = (key: string): EvalValue => {
    if (key in cache) return cache[key];
    if (visiting.has(key)) return { error: '#CYCLE!' };

    const cell = sheet.cells[key];
    if (!cell || cell.raw === '') {
      cache[key] = null;
      return null;
    }

    const raw = cell.raw;
    if (!raw.startsWith('=')) {
      const trimmed = raw.trim();
      if (cell.style?.numFormat === 'text') {
        cache[key] = raw;
        return raw;
      }
      if (trimmed.toUpperCase() === 'TRUE') {
        cache[key] = true;
        return true;
      }
      if (trimmed.toUpperCase() === 'FALSE') {
        cache[key] = false;
        return false;
      }
      // Accept plain numeric or percentage strings as numeric values
      if (/^-?\d{1,3}(,\d{3})*(\.\d+)?%?$|^-?\d*(\.\d+)?%?$/.test(trimmed) && trimmed !== '' && trimmed !== '.' && trimmed !== '-' && trimmed !== '%') {
        if (trimmed.endsWith('%')) {
          const n = Number(trimmed.slice(0, -1).replace(/,/g, ''));
          if (Number.isFinite(n)) {
            cache[key] = n / 100;
            return cache[key];
          }
        } else {
          const n = Number(trimmed.replace(/,/g, ''));
          if (Number.isFinite(n)) {
            cache[key] = n;
            return n;
          }
        }
      }
      // Currency input like "$1,250.50"
      if (/^[$€£]-?\d{1,3}(,\d{3})*(\.\d+)?$|^[$€£]-?\d+(\.\d+)?$/.test(trimmed)) {
        const n = Number(trimmed.slice(1).replace(/,/g, ''));
        if (Number.isFinite(n)) {
          cache[key] = n;
          return n;
        }
      }
      cache[key] = raw;
      return raw;
    }

    visiting.add(key);
    try {
      const tokens = tokenize(raw.slice(1));
      let pos = 0;

      const peek = () => tokens[pos];
      const consume = () => tokens[pos++];

      const evalRange = (aRef: string, bRef: string): EvalValue[] => {
        const a = parseCellRef(aRef);
        const b = parseCellRef(bRef);
        if (!a || !b) throw new Error('#REF!');
        const r1 = Math.min(a.row, b.row);
        const r2 = Math.max(a.row, b.row);
        const c1 = Math.min(a.col, b.col);
        const c2 = Math.max(a.col, b.col);
        const vals: EvalValue[] = [];
        for (let r = r1; r <= r2; r++) {
          for (let c = c1; c <= c2; c++) {
            vals.push(evalCell(cellKey(r, c)));
          }
        }
        return vals;
      };

      const parseComparison = (): EvalValue => {
        let left = parseConcat();
        while (peek().type === 'op' && ['=', '<>', '<', '>', '<=', '>='].includes(peek().value)) {
          const op = consume().value;
          const right = parseConcat();
          if (isErrorValue(left)) return left;
          if (isErrorValue(right)) return right;
          const cmp = compareValues(left, right);
          if (op === '=') left = cmp === 0;
          else if (op === '<>') left = cmp !== 0;
          else if (op === '<') left = cmp < 0;
          else if (op === '>') left = cmp > 0;
          else if (op === '<=') left = cmp <= 0;
          else if (op === '>=') left = cmp >= 0;
        }
        return left;
      };

      const parseConcat = (): EvalValue => {
        let left = parseAddSub();
        while (peek().type === 'op' && peek().value === '&') {
          consume();
          const right = parseAddSub();
          left = toString(left) + toString(right);
        }
        return left;
      };

      const parseAddSub = (): EvalValue => {
        let left = parseMulDiv();
        while (peek().type === 'op' && (peek().value === '+' || peek().value === '-')) {
          const op = consume().value;
          const right = parseMulDiv();
          const a = toNumber(left);
          const b = toNumber(right);
          left = op === '+' ? a + b : a - b;
        }
        return left;
      };

      const parseMulDiv = (): EvalValue => {
        let left = parsePower();
        while (peek().type === 'op' && (peek().value === '*' || peek().value === '/')) {
          const op = consume().value;
          const right = parsePower();
          const a = toNumber(left);
          const b = toNumber(right);
          if (op === '/') {
            if (b === 0) throw new Error('#DIV/0!');
            left = a / b;
          } else {
            left = a * b;
          }
        }
        return left;
      };

      const parsePower = (): EvalValue => {
        let left = parseUnary();
        if (peek().type === 'op' && peek().value === '^') {
          consume();
          const right = parsePower();
          left = Math.pow(toNumber(left), toNumber(right));
        }
        return left;
      };

      const parseUnary = (): EvalValue => {
        if (peek().type === 'op' && peek().value === '-') {
          consume();
          return -toNumber(parseUnary());
        }
        if (peek().type === 'op' && peek().value === '+') {
          consume();
          return toNumber(parseUnary());
        }
        return parsePostfix();
      };

      const parsePostfix = (): EvalValue => {
        let val = parsePrimary();
        while (peek().type === 'percent') {
          consume();
          val = toNumber(val) / 100;
        }
        return val;
      };

      const parseArg = (): EvalArg => {
        if (peek().type === 'ref' && tokens[pos + 1]?.type === 'colon' && tokens[pos + 2]?.type === 'ref') {
          const start = consume().value;
          consume(); // :
          const end = consume().value;
          return evalRange(start, end);
        }
        return parseComparison();
      };

      const parsePrimary = (): EvalValue => {
        const tok = peek();
        if (tok.type === 'number') {
          consume();
          return Number(tok.value);
        }
        if (tok.type === 'string') {
          consume();
          return tok.value;
        }
        if (tok.type === 'bool') {
          consume();
          return tok.value === 'TRUE';
        }
        if (tok.type === 'ref') {
          consume();
          const parsed = parseCellRef(tok.value);
          if (!parsed) throw new Error('#REF!');
          return evalCell(cellKey(parsed.row, parsed.col));
        }
        if (tok.type === 'ident') {
          const name = consume().value;
          if (peek().type !== 'lparen') throw new Error('#NAME?');
          consume(); // (

          if (name === 'IF') {
            const cond = parseComparison();
            const isTrue = isErrorValue(cond) ? cond : typeof cond === 'boolean' ? cond : toNumber(cond) !== 0;
            let trueVal: EvalValue = true;
            let falseVal: EvalValue = false;
            if (peek().type === 'comma') {
              consume();
              if (isErrorValue(isTrue)) {
                skipBalancedArg();
              } else if (isTrue) {
                trueVal = parseComparison();
              } else {
                skipBalancedArg();
              }
            }
            if (peek().type === 'comma') {
              consume();
              if (isErrorValue(isTrue)) {
                skipBalancedArg();
              } else if (!isTrue) {
                falseVal = parseComparison();
              } else {
                skipBalancedArg();
              }
            }
            if (peek().type !== 'rparen') throw new Error('#ERROR!');
            consume();
            if (isErrorValue(isTrue)) return isTrue;
            return isTrue ? trueVal : falseVal;
          }

          if (name === 'IFERROR') {
            let first: EvalValue;
            try {
              first = parseComparison();
            } catch (e) {
              first = { error: e instanceof Error ? e.message : '#ERROR!' };
            }
            let fallback: EvalValue = '';
            if (peek().type === 'comma') {
              consume();
              if (isErrorValue(first)) {
                fallback = parseComparison();
              } else {
                skipBalancedArg();
              }
            }
            if (peek().type !== 'rparen') throw new Error('#ERROR!');
            consume();
            return isErrorValue(first) ? fallback : first;
          }

          const args: EvalArg[] = [];
          if (peek().type !== 'rparen') {
            args.push(parseArg());
            while (peek().type === 'comma') {
              consume();
              args.push(parseArg());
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

      const skipBalancedArg = () => {
        let depth = 0;
        while (peek().type !== 'eof') {
          if (peek().type === 'lparen') depth++;
          else if (peek().type === 'rparen') {
            if (depth === 0) return;
            depth--;
          } else if (peek().type === 'comma' && depth === 0) {
            return;
          }
          consume();
        }
      };

      const result = parseComparison();
      if (peek().type !== 'eof') throw new Error('#ERROR!');
      cache[key] = result;
      return result;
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
  return cache;
}

export function formatDisplayValue(val: EvalValue, style?: CellStyle): string {
  if (val === null || val === undefined) return '';
  if (isErrorValue(val)) return val.error;
  if (typeof val === 'boolean') return val ? 'TRUE' : 'FALSE';
  if (typeof val === 'string') return val;

  const numFormat = style?.numFormat ?? 'auto';
  const dec = style?.decimals;
  const currency = style?.currencySymbol ?? '$';

  if (numFormat === 'currency') {
    const d = dec ?? 2;
    const abs = Math.abs(val).toLocaleString(undefined, {
      minimumFractionDigits: d,
      maximumFractionDigits: d,
    });
    return val < 0 ? `-${currency}${abs}` : `${currency}${abs}`;
  }
  if (numFormat === 'percent') {
    const d = dec ?? 1;
    return `${(val * 100).toLocaleString(undefined, {
      minimumFractionDigits: d,
      maximumFractionDigits: d,
    })}%`;
  }
  if (numFormat === 'integer') {
    return Math.round(val).toLocaleString();
  }
  if (numFormat === 'number') {
    const d = dec ?? 2;
    return val.toLocaleString(undefined, {
      minimumFractionDigits: d,
      maximumFractionDigits: d,
    });
  }
  if (numFormat === 'text') {
    return String(val);
  }
  if (dec !== undefined) {
    return val.toLocaleString(undefined, {
      minimumFractionDigits: dec,
      maximumFractionDigits: dec,
    });
  }
  // Auto format: avoid ugly floating point artifacts like 0.30000000000000004
  const rounded = Math.round(val * 1e10) / 1e10;
  return String(rounded);
}

// Shift relative cell references inside formulas (used for Fill Handle & Paste)
export function shiftFormula(formula: string, dRow: number, dCol: number): string {
  if (!formula.startsWith('=')) return formula;
  return formula.replace(
    /("[^"]*")|(\$?)([A-Za-z]{1,3})(\$?)(\d{1,6})(?!\s*\()/g,
    (match, strLit, absC, colStr, absR, rowStr) => {
      if (strLit) return strLit;
      const col = colLetterToIndex(colStr);
      const row = parseInt(rowStr, 10) - 1;
      const newCol = absC ? col : col + dCol;
      const newRow = absR ? row : row + dRow;
      if (newCol < 0 || newRow < 0) return '#REF!';
      return `${absC}${colIndexToLetter(newCol)}${absR}${newRow + 1}`;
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
      const cell = sheet.cells[k];
      if (!cell || cell.raw === '') {
        cols.push('');
        continue;
      }
      if (useFormulas) {
        cols.push(escapeField(cell.raw));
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
      if (!cell || cell.raw === '') continue;
      count++;
      const val = evaluated[k];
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
  { name: 'SUM', signature: 'SUM(A1:A10)', desc: 'Adds all numbers in a range' },
  { name: 'AVERAGE', signature: 'AVERAGE(A1:A10)', desc: 'Average of numeric cells' },
  { name: 'COUNT', signature: 'COUNT(A1:A10)', desc: 'Counts cells containing numbers' },
  { name: 'COUNTA', signature: 'COUNTA(A1:A10)', desc: 'Counts non-empty cells' },
  { name: 'MIN', signature: 'MIN(A1:A10)', desc: 'Lowest number in range' },
  { name: 'MAX', signature: 'MAX(A1:A10)', desc: 'Highest number in range' },
  { name: 'MEDIAN', signature: 'MEDIAN(A1:A10)', desc: 'Middle value in range' },
  { name: 'IF', signature: 'IF(A1>0, "Yes", "No")', desc: 'Conditional branch' },
  { name: 'IFERROR', signature: 'IFERROR(A1/B1, 0)', desc: 'Fallback when a formula errors' },
  { name: 'SUMIF', signature: 'SUMIF(A1:A10, "Food", B1:B10)', desc: 'Sum cells matching criteria' },
  { name: 'COUNTIF', signature: 'COUNTIF(A1:A10, ">100")', desc: 'Count cells matching criteria' },
  { name: 'ROUND', signature: 'ROUND(A1, 2)', desc: 'Rounds number to decimal places' },
  { name: 'ABS', signature: 'ABS(A1)', desc: 'Absolute value' },
  { name: 'CONCAT', signature: 'CONCAT(A1, " ", B1)', desc: 'Joins text values together' },
  { name: 'TODAY', signature: 'TODAY()', desc: 'Current date (YYYY-MM-DD)' },
] as const;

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
          cells: s.cells || {},
          colWidths: s.colWidths || {},
          rowHeights: s.rowHeights || {},
          frozenRows: s.frozenRows || 0,
          ...(s.sqlSource && typeof s.sqlSource.query === 'string' && typeof s.sqlSource.fileName === 'string'
            ? { sqlSource: s.sqlSource }
            : {}),
        })),
        activeSheetId: parsed.activeSheetId || parsed.sheets[0].id,
        updatedAt: parsed.updatedAt || new Date().toISOString(),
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

export function buildCellData(raw: string, existingStyle?: CellStyle): CellData | undefined {
  if (raw === '' && !existingStyle) return undefined;
  return existingStyle ? { raw, style: existingStyle } : { raw };
}
