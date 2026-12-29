import type { PivotAggFn } from './types';

export type PivotAstNode =
  | { type: 'number'; value: number }
  | { type: 'string'; value: string }
  | { type: 'boolean'; value: boolean }
  | { type: 'field'; name: string }
  | { type: 'unary'; op: '+' | '-'; expr: PivotAstNode }
  | { type: 'binary'; op: BinaryOp; left: PivotAstNode; right: PivotAstNode }
  | { type: 'call'; name: string; args: PivotAstNode[] };

type BinaryOp =
  | '+'
  | '-'
  | '*'
  | '/'
  | '^'
  | '='
  | '<>'
  | '!='
  | '<'
  | '<='
  | '>'
  | '>=';

type Token =
  | { type: 'number'; value: number; pos: number }
  | { type: 'string'; value: string; pos: number }
  | { type: 'field'; name: string; pos: number }
  | { type: 'ident'; name: string; pos: number }
  | { type: 'op'; op: string; pos: number }
  | { type: 'lparen'; pos: number }
  | { type: 'rparen'; pos: number }
  | { type: 'comma'; pos: number }
  | { type: 'eof'; pos: number };

export type PivotFormulaParseResult =
  | { ok: true; ast: PivotAstNode; referencedFields: string[] }
  | { ok: false; error: string };

export type PivotFormulaValidationResult =
  | { ok: true; ast: PivotAstNode; referencedFields: string[] }
  | { ok: false; error: string; missingFields?: string[] };

export type PivotFormulaEvalResult =
  | { ok: true; value: number | null; displayText?: string }
  | { ok: false; error: string };

type RuntimeVal = number | string | boolean | null;

const AGG_FN_MAP: Record<string, PivotAggFn> = {
  SUM: 'sum',
  AVG: 'average',
  AVERAGE: 'average',
  COUNT: 'count',
  COUNTA: 'counta',
  MIN: 'min',
  MAX: 'max',
  MEDIAN: 'median',
  PRODUCT: 'product',
  DISTINCT: 'distinct',
};

const ROW_FILTER_TARGET_IFS_MAP: Record<string, PivotAggFn> = {
  SUMIFS: 'sum',
  AVERAGEIFS: 'average',
  AVGIFS: 'average',
  MINIFS: 'min',
  MAXIFS: 'max',
  DISTINCTIFS: 'distinct',
  COUNTDISTINCTIFS: 'distinct',
};

const ROW_FILTER_SINGLE_IF_MAP: Record<string, PivotAggFn> = {
  SUMIF: 'sum',
  AVERAGEIF: 'average',
  AVGIF: 'average',
};

const KNOWN_SCALAR_FNS = new Set([
  'IF',
  'IFERROR',
  'COALESCE',
  'AND',
  'OR',
  'NOT',
  'ABS',
  'ROUND',
  'ROUNDUP',
  'ROUNDDOWN',
  'INT',
  'FLOOR',
  'CEIL',
  'CEILING',
  'MOD',
  'SQRT',
  'POW',
]);

function isRowFilterFn(name: string): boolean {
  return (
    name in ROW_FILTER_TARGET_IFS_MAP ||
    name in ROW_FILTER_SINGLE_IF_MAP ||
    name === 'COUNTIF' ||
    name === 'COUNTIFS'
  );
}

function isRowConditionExpr(node: PivotAstNode): boolean {
  if (node.type === 'binary') {
    return (
      node.op === '=' ||
      node.op === '<>' ||
      node.op === '!=' ||
      node.op === '<' ||
      node.op === '<=' ||
      node.op === '>' ||
      node.op === '>='
    );
  }
  if (node.type === 'call') {
    return node.name === 'AND' || node.name === 'OR' || node.name === 'NOT';
  }
  return false;
}

export interface PivotRowCellValue {
  raw: number | string | boolean | null | { error: string };
  display: string;
  num: number | null;
  isEmpty: boolean;
}

export interface PivotRowFilterContext {
  rowCount: number;
  getCell: (rowIdx: number, fieldName: string) => PivotRowCellValue | null;
  aggregateMatching: (fieldName: string, agg: PivotAggFn, rowIndices: number[]) => number | null;
}

export interface PivotFormulaSnippet {
  label: string;
  insert: string;
  cursorOffset: number;
  title: string;
}

export const PIVOT_FORMULA_SNIPPETS: PivotFormulaSnippet[] = [
  { label: 'SUM', insert: 'SUM()', cursorOffset: -1, title: 'Sum of a field in this group' },
  { label: 'AVG', insert: 'AVG()', cursorOffset: -1, title: 'Average of a field in this group' },
  { label: 'COUNT', insert: 'COUNT()', cursorOffset: -1, title: 'Numeric count of a field' },
  { label: 'MIN', insert: 'MIN()', cursorOffset: -1, title: 'Minimum value' },
  { label: 'MAX', insert: 'MAX()', cursorOffset: -1, title: 'Maximum value' },
  {
    label: 'SUMIF',
    insert: 'SUMIF(, , "")',
    cursorOffset: -7,
    title: 'SUMIF([Value], [Filter], "criteria") or SUMIF([Value], [Filter] = "x")',
  },
  {
    label: 'SUMIFS',
    insert: 'SUMIFS(, , "")',
    cursorOffset: -7,
    title: 'SUMIFS([Value], [Filter1], "criteria1", ...)',
  },
  {
    label: 'COUNTIF',
    insert: 'COUNTIF(, "")',
    cursorOffset: -5,
    title: 'COUNTIF([Filter], "criteria") or COUNTIF([Filter] = "x")',
  },
  {
    label: 'COUNTIFS',
    insert: 'COUNTIFS(, "")',
    cursorOffset: -5,
    title: 'COUNTIFS([Filter1], "criteria1", ...)',
  },
  {
    label: 'AVGIFS',
    insert: 'AVGIFS(, , "")',
    cursorOffset: -7,
    title: 'AVGIFS([Value], [Filter1], "criteria1", ...)',
  },
  {
    label: 'MINIFS',
    insert: 'MINIFS(, , "")',
    cursorOffset: -7,
    title: 'MINIFS([Value], [Filter1], "criteria1", ...)',
  },
  {
    label: 'MAXIFS',
    insert: 'MAXIFS(, , "")',
    cursorOffset: -7,
    title: 'MAXIFS([Value], [Filter1], "criteria1", ...)',
  },
  { label: 'IF', insert: 'IF(, , )', cursorOffset: -5, title: 'IF(condition, trueValue, falseValue)' },
  { label: 'IFERROR', insert: 'IFERROR(, 0)', cursorOffset: -4, title: 'IFERROR(expression, fallback)' },
  { label: 'ROUND', insert: 'ROUND(, 2)', cursorOffset: -4, title: 'ROUND(number, digits)' },
  { label: 'ABS', insert: 'ABS()', cursorOffset: -1, title: 'Absolute value' },
];

export function formatPivotFieldToken(fieldName: string): string {
  return `[${fieldName.replace(/]/g, ']]')}]`;
}

function tokenize(input: string): { ok: true; tokens: Token[] } | { ok: false; error: string } {
  const tokens: Token[] = [];
  let i = 0;
  const len = input.length;

  while (i < len) {
    const ch = input[i];

    // Skip whitespace
    if (ch === ' ' || ch === '\t' || ch === '\n' || ch === '\r') {
      i++;
      continue;
    }

    // Field token: [Field Name] (with ]] escaping literal ])
    if (ch === '[') {
      const start = i;
      i++;
      let name = '';
      let closed = false;
      while (i < len) {
        if (input[i] === ']') {
          if (i + 1 < len && input[i + 1] === ']') {
            name += ']';
            i += 2;
            continue;
          }
          i++;
          closed = true;
          break;
        }
        name += input[i];
        i++;
      }
      if (!closed) {
        return { ok: false, error: 'Unclosed field bracket [ — add a closing ]' };
      }
      const trimmed = name.trim();
      if (!trimmed) {
        return { ok: false, error: 'Empty field reference []' };
      }
      tokens.push({ type: 'field', name: trimmed, pos: start });
      continue;
    }

    // String literal
    if (ch === '"' || ch === "'") {
      const quote = ch;
      const start = i;
      i++;
      let str = '';
      let closed = false;
      while (i < len) {
        if (input[i] === '\\' && i + 1 < len) {
          str += input[i + 1];
          i += 2;
          continue;
        }
        if (input[i] === quote) {
          if (i + 1 < len && input[i + 1] === quote) {
            str += quote;
            i += 2;
            continue;
          }
          i++;
          closed = true;
          break;
        }
        str += input[i];
        i++;
      }
      if (!closed) {
        return { ok: false, error: `Unclosed string literal (${quote})` };
      }
      tokens.push({ type: 'string', value: str, pos: start });
      continue;
    }

    // Number literal (supports decimals & scientific notation)
    if (
      (ch >= '0' && ch <= '9') ||
      (ch === '.' && i + 1 < len && input[i + 1] >= '0' && input[i + 1] <= '9')
    ) {
      const start = i;
      let sawDot = false;
      while (i < len && ((input[i] >= '0' && input[i] <= '9') || (!sawDot && input[i] === '.'))) {
        if (input[i] === '.') sawDot = true;
        i++;
      }
      if (i < len && (input[i] === 'e' || input[i] === 'E')) {
        const expPos = i;
        i++;
        if (i < len && (input[i] === '+' || input[i] === '-')) i++;
        const digitStart = i;
        while (i < len && input[i] >= '0' && input[i] <= '9') i++;
        if (i === digitStart) i = expPos;
      }
      const rawNum = input.slice(start, i);
      const val = Number(rawNum);
      if (!Number.isFinite(val)) {
        return { ok: false, error: `Invalid number "${rawNum}"` };
      }
      tokens.push({ type: 'number', value: val, pos: start });
      continue;
    }

    // Two-character comparison operators
    if (i + 1 < len) {
      const two = input.slice(i, i + 2);
      if (two === '<>' || two === '!=' || two === '<=' || two === '>=') {
        tokens.push({ type: 'op', op: two, pos: i });
        i += 2;
        continue;
      }
      if (two === '==') {
        tokens.push({ type: 'op', op: '=', pos: i });
        i += 2;
        continue;
      }
    }

    // Single-character operators and punctuation
    if (ch === '+' || ch === '-' || ch === '*' || ch === '/' || ch === '^' || ch === '=' || ch === '<' || ch === '>') {
      tokens.push({ type: 'op', op: ch, pos: i });
      i++;
      continue;
    }
    if (ch === '(') {
      tokens.push({ type: 'lparen', pos: i });
      i++;
      continue;
    }
    if (ch === ')') {
      tokens.push({ type: 'rparen', pos: i });
      i++;
      continue;
    }
    if (ch === ',') {
      tokens.push({ type: 'comma', pos: i });
      i++;
      continue;
    }

    // Identifier (function name or TRUE/FALSE)
    if ((ch >= 'a' && ch <= 'z') || (ch >= 'A' && ch <= 'Z') || ch === '_') {
      const start = i;
      while (
        i < len &&
        ((input[i] >= 'a' && input[i] <= 'z') ||
          (input[i] >= 'A' && input[i] <= 'Z') ||
          (input[i] >= '0' && input[i] <= '9') ||
          input[i] === '_')
      ) {
        i++;
      }
      tokens.push({ type: 'ident', name: input.slice(start, i), pos: start });
      continue;
    }

    return { ok: false, error: `Unexpected character "${ch}"` };
  }

  tokens.push({ type: 'eof', pos: len });
  return { ok: true, tokens };
}

class Parser {
  private tokens: Token[];
  private pos = 0;
  public fields = new Set<string>();

  constructor(tokens: Token[]) {
    this.tokens = tokens;
  }

  private peek(): Token {
    return this.tokens[this.pos] ?? { type: 'eof', pos: 0 };
  }

  private advance(): Token {
    const t = this.peek();
    this.pos++;
    return t;
  }

  public parse(): PivotAstNode {
    const expr = this.parseComparison();
    const next = this.peek();
    if (next.type !== 'eof') {
      if (next.type === 'rparen') {
        throw new Error('Unexpected closing parenthesis )');
      }
      if (next.type === 'comma') {
        throw new Error('Unexpected comma outside a function call');
      }
      throw new Error('Unexpected token in formula');
    }
    return expr;
  }

  private parseComparison(): PivotAstNode {
    let left = this.parseAdditive();
    while (true) {
      const t = this.peek();
      if (
        t.type === 'op' &&
        (t.op === '=' || t.op === '<>' || t.op === '!=' || t.op === '<' || t.op === '<=' || t.op === '>' || t.op === '>=')
      ) {
        this.advance();
        const right = this.parseAdditive();
        left = { type: 'binary', op: t.op as BinaryOp, left, right };
      } else {
        break;
      }
    }
    return left;
  }

  private parseAdditive(): PivotAstNode {
    let left = this.parseMultiplicative();
    while (true) {
      const t = this.peek();
      if (t.type === 'op' && (t.op === '+' || t.op === '-')) {
        this.advance();
        const right = this.parseMultiplicative();
        left = { type: 'binary', op: t.op, left, right };
      } else {
        break;
      }
    }
    return left;
  }

  private parseMultiplicative(): PivotAstNode {
    let left = this.parseUnary();
    while (true) {
      const t = this.peek();
      if (t.type === 'op' && (t.op === '*' || t.op === '/')) {
        this.advance();
        const right = this.parseUnary();
        left = { type: 'binary', op: t.op, left, right };
      } else {
        break;
      }
    }
    return left;
  }

  private parseUnary(): PivotAstNode {
    const t = this.peek();
    if (t.type === 'op' && (t.op === '+' || t.op === '-')) {
      this.advance();
      return { type: 'unary', op: t.op, expr: this.parseUnary() };
    }
    return this.parsePower();
  }

  private parsePower(): PivotAstNode {
    const base = this.parsePrimary();
    const t = this.peek();
    if (t.type === 'op' && t.op === '^') {
      this.advance();
      // Right-associative exponentiation
      const exponent = this.parseUnary();
      return { type: 'binary', op: '^', left: base, right: exponent };
    }
    return base;
  }

  private parsePrimary(): PivotAstNode {
    const t = this.peek();

    if (t.type === 'number') {
      this.advance();
      return { type: 'number', value: t.value };
    }
    if (t.type === 'string') {
      this.advance();
      return { type: 'string', value: t.value };
    }
    if (t.type === 'field') {
      this.advance();
      this.fields.add(t.name);
      return { type: 'field', name: t.name };
    }
    if (t.type === 'lparen') {
      this.advance();
      if (this.peek().type === 'rparen') {
        throw new Error('Empty parentheses ()');
      }
      const inner = this.parseComparison();
      if (this.peek().type !== 'rparen') {
        throw new Error('Unclosed parenthesis ( — add a closing )');
      }
      this.advance();
      return inner;
    }
    if (t.type === 'ident') {
      this.advance();
      const upper = t.name.toUpperCase();
      if (this.peek().type === 'lparen') {
        if (!AGG_FN_MAP[upper] && !isRowFilterFn(upper) && !KNOWN_SCALAR_FNS.has(upper)) {
          throw new Error(`Unknown function "${t.name}"`);
        }
        this.advance(); // consume (
        const args: PivotAstNode[] = [];
        if (this.peek().type !== 'rparen') {
          while (true) {
            args.push(this.parseComparison());
            if (this.peek().type === 'comma') {
              this.advance();
              if (this.peek().type === 'rparen') {
                throw new Error(`Trailing comma in ${upper}()`);
              }
            } else {
              break;
            }
          }
        }
        if (this.peek().type !== 'rparen') {
          throw new Error(`Unclosed parenthesis in ${upper}()`);
        }
        this.advance(); // consume )
        validateCallArity(upper, args);
        return { type: 'call', name: upper, args };
      }
      if (upper === 'TRUE') return { type: 'boolean', value: true };
      if (upper === 'FALSE') return { type: 'boolean', value: false };
      throw new Error(`Wrap field names in brackets, e.g. [${t.name}]`);
    }
    if (t.type === 'eof') {
      throw new Error('Formula is incomplete');
    }
    if (t.type === 'op') {
      throw new Error(`Unexpected operator "${t.op}"`);
    }
    if (t.type === 'rparen') {
      throw new Error('Unexpected closing parenthesis )');
    }
    throw new Error('Invalid syntax in formula');
  }
}

function validateCallArity(name: string, args: PivotAstNode[]): void {
  const n = args.length;
  if (AGG_FN_MAP[name]) {
    if (n === 0) throw new Error(`${name}() requires a field or expression`);
    if (
      (name === 'COUNT' ||
        name === 'COUNTA' ||
        name === 'MEDIAN' ||
        name === 'DISTINCT') &&
      (n !== 1 || args[0].type !== 'field')
    ) {
      throw new Error(`${name}() requires a single [Field] argument`);
    }
    return;
  }
  if (name in ROW_FILTER_TARGET_IFS_MAP) {
    if (n < 3 || (n - 1) % 2 !== 0) {
      throw new Error(`${name}() takes [ValueField], followed by one or more [FilterField], criteria pairs`);
    }
    if (args[0].type !== 'field') {
      throw new Error(`${name}() first argument must be a [Field]`);
    }
    for (let i = 1; i < n; i += 2) {
      if (args[i].type !== 'field') {
        throw new Error(`${name}() filter argument ${i + 1} must be a [Field]`);
      }
    }
    return;
  }
  if (name in ROW_FILTER_SINGLE_IF_MAP) {
    if (n === 2) {
      if (isRowConditionExpr(args[1])) {
        return;
      }
      if (args[0].type !== 'field') {
        throw new Error(`${name}([Field], criteria) first argument must be a [Field]`);
      }
      return;
    }
    if (n === 3) {
      if (args[0].type !== 'field' || args[1].type !== 'field') {
        throw new Error(`${name}() takes [ValueField], [FilterField], criteria`);
      }
      return;
    }
    throw new Error(`${name}() takes 2 or 3 arguments`);
  }
  if (name === 'COUNTIFS') {
    if (n < 2 || n % 2 !== 0) {
      throw new Error('COUNTIFS() takes one or more [FilterField], criteria pairs');
    }
    for (let i = 0; i < n; i += 2) {
      if (args[i].type !== 'field') {
        throw new Error(`COUNTIFS() filter argument ${i + 1} must be a [Field]`);
      }
    }
    return;
  }
  if (name === 'COUNTIF') {
    if (n === 1) {
      if (!isRowConditionExpr(args[0])) {
        throw new Error('COUNTIF() with 1 argument requires a condition like [Status] = "Paid"');
      }
      return;
    }
    if (n === 2) {
      if (args[0].type !== 'field') {
        throw new Error('COUNTIF() first argument must be a [Field]');
      }
      return;
    }
    throw new Error('COUNTIF() takes 1 or 2 arguments');
  }
  switch (name) {
    case 'IF':
      if (n < 2 || n > 3) throw new Error('IF() takes 2 or 3 arguments');
      return;
    case 'IFERROR':
      if (n !== 2) throw new Error('IFERROR() takes 2 arguments');
      return;
    case 'COALESCE':
      if (n < 1) throw new Error('COALESCE() requires at least 1 argument');
      return;
    case 'AND':
    case 'OR':
      if (n < 1) throw new Error(`${name}() requires at least 1 argument`);
      return;
    case 'NOT':
    case 'ABS':
    case 'INT':
    case 'FLOOR':
    case 'CEIL':
    case 'CEILING':
    case 'SQRT':
      if (n !== 1) throw new Error(`${name}() takes 1 argument`);
      return;
    case 'ROUND':
    case 'ROUNDUP':
    case 'ROUNDDOWN':
      if (n < 1 || n > 2) throw new Error(`${name}() takes 1 or 2 arguments`);
      return;
    case 'MOD':
    case 'POW':
      if (n !== 2) throw new Error(`${name}() takes 2 arguments`);
      return;
    default:
      return;
  }
}

export function parsePivotFormula(raw: string): PivotFormulaParseResult {
  const trimmed = raw.trim().replace(/^=/, '').trim();
  if (!trimmed) {
    return { ok: false, error: 'Enter a formula' };
  }
  const tok = tokenize(trimmed);
  if (!tok.ok) return tok;
  try {
    const parser = new Parser(tok.tokens);
    const ast = parser.parse();
    return {
      ok: true,
      ast,
      referencedFields: Array.from(parser.fields),
    };
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : 'Invalid formula' };
  }
}

export function extractPivotFormulaFields(raw: string): string[] {
  const parsed = parsePivotFormula(raw);
  return parsed.ok ? parsed.referencedFields : [];
}

export function validatePivotFormula(
  raw: string,
  availableFields: string[],
): PivotFormulaValidationResult {
  const parsed = parsePivotFormula(raw);
  if (!parsed.ok) return parsed;
  const availableLower = new Set(availableFields.map((f) => f.toLowerCase()));
  const missingFields = parsed.referencedFields.filter((f) => !availableLower.has(f.toLowerCase()));
  if (missingFields.length > 0) {
    return {
      ok: false,
      error:
        missingFields.length === 1
          ? `Unknown field [${missingFields[0]}]`
          : `Unknown fields: ${missingFields.map((f) => `[${f}]`).join(', ')}`,
      missingFields,
    };
  }
  return parsed;
}

class EvalError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'EvalError';
  }
}

function stripNumericFormatting(raw: string): string {
  return raw.trim().replace(/[$€£¥₹,\s]/g, '');
}

function arrayMin(nums: number[]): number {
  let m = nums[0];
  for (let i = 1; i < nums.length; i++) if (nums[i] < m) m = nums[i];
  return m;
}

function arrayMax(nums: number[]): number {
  let m = nums[0];
  for (let i = 1; i < nums.length; i++) if (nums[i] > m) m = nums[i];
  return m;
}

function toNum(v: RuntimeVal): number {
  if (v === null || v === undefined) return 0;
  if (typeof v === 'number') {
    if (!Number.isFinite(v)) throw new EvalError('Invalid number');
    return v;
  }
  if (typeof v === 'boolean') return v ? 1 : 0;
  const cleaned = stripNumericFormatting(v);
  if (!cleaned) return 0;
  if (cleaned.endsWith('%')) {
    const p = Number(cleaned.slice(0, -1));
    if (Number.isFinite(p)) return p / 100;
  }
  const n = Number(cleaned);
  if (!Number.isFinite(n)) throw new EvalError(`Cannot use "${v}" as a number`);
  return n;
}

function toBool(v: RuntimeVal): boolean {
  if (v === null || v === undefined) return false;
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0 && Number.isFinite(v);
  const lower = v.trim().toLowerCase();
  if (lower === '' || lower === 'false' || lower === '0') return false;
  return true;
}

function roundTo(val: number, digits: number, mode: 'round' | 'up' | 'down'): number {
  const factor = Math.pow(10, Math.round(digits));
  if (!Number.isFinite(factor) || factor === 0) throw new EvalError('Invalid rounding digits');
  const scaled = val * factor;
  let r: number;
  if (mode === 'up') r = scaled >= 0 ? Math.ceil(scaled - 1e-12) : Math.floor(scaled + 1e-12);
  else if (mode === 'down') r = Math.trunc(scaled);
  else r = (val < 0 ? -1 : 1) * Math.round((Math.abs(val) + Number.EPSILON) * factor);
  const res = r / factor;
  if (!Number.isFinite(res)) throw new EvalError('Numeric overflow');
  return Object.is(res, -0) ? 0 : res;
}

function parseNumericCriteria(raw: string): number | null {
  const cleaned = stripNumericFormatting(raw);
  if (!cleaned) return null;
  if (cleaned.endsWith('%')) {
    const p = Number(cleaned.slice(0, -1));
    return Number.isFinite(p) ? p / 100 : null;
  }
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : null;
}

function matchesPivotCriteria(cell: PivotRowCellValue | null, criteria: RuntimeVal): boolean {
  if (!cell) return false;
  if (cell.raw !== null && typeof cell.raw === 'object' && 'error' in cell.raw) return false;

  const valStr = cell.display.trim().toLowerCase();

  if (typeof criteria === 'string') {
    const trimmed = criteria.trim();
    const match = trimmed.match(/^(>=|<=|<>|!=|>|<|=)(.*)$/);
    if (match) {
      const op = match[1];
      const rhsRaw = match[2].trim();
      const rhsNum = parseNumericCriteria(rhsRaw);
      if (rhsNum !== null && cell.num !== null && rhsRaw !== '') {
        if (op === '>=') return cell.num >= rhsNum;
        if (op === '<=') return cell.num <= rhsNum;
        if (op === '>') return cell.num > rhsNum;
        if (op === '<') return cell.num < rhsNum;
        if (op === '<>' || op === '!=') return cell.num !== rhsNum;
        if (op === '=') return cell.num === rhsNum;
      }
      const rhsStr = rhsRaw.toLowerCase();
      if (op === '<>' || op === '!=') return valStr !== rhsStr;
      if (op === '=') return valStr === rhsStr;
      return false;
    }

    const critLower = trimmed.toLowerCase();
    if (critLower === '') return cell.isEmpty;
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
    const cNum = parseNumericCriteria(trimmed);
    if (cNum !== null && cell.num !== null) {
      return cell.num === cNum;
    }
    return valStr === critLower;
  }

  if (typeof criteria === 'number') {
    return cell.num !== null && cell.num === criteria;
  }

  if (typeof criteria === 'boolean') {
    if (typeof cell.raw === 'boolean') return cell.raw === criteria;
    return valStr === (criteria ? 'true' : 'false');
  }

  return cell.isEmpty;
}

function cellToRuntimeVal(cell: PivotRowCellValue | null): RuntimeVal {
  if (!cell || cell.isEmpty) return null;
  if (cell.raw !== null && typeof cell.raw === 'object' && 'error' in cell.raw) {
    throw new EvalError(cell.raw.error);
  }
  if (cell.num !== null) return cell.num;
  if (typeof cell.raw === 'boolean') return cell.raw;
  return cell.display;
}

function evalBinaryOp(op: BinaryOp, lv: RuntimeVal, rv: RuntimeVal): RuntimeVal {
  if (
    op === '=' ||
    op === '<>' ||
    op === '!=' ||
    op === '<' ||
    op === '<=' ||
    op === '>' ||
    op === '>='
  ) {
    if (op === '=' || op === '<>' || op === '!=') {
      let eq: boolean;
      if (typeof lv === 'boolean' && typeof rv === 'boolean') {
        eq = lv === rv;
      } else if (typeof lv === 'string' || typeof rv === 'string') {
        const ls = lv === null ? '' : String(lv).trim().toLowerCase();
        const rs = rv === null ? '' : String(rv).trim().toLowerCase();
        const ln = ls === '' ? null : parseNumericCriteria(ls);
        const rn = rs === '' ? null : parseNumericCriteria(rs);
        eq = ln !== null && rn !== null ? ln === rn : ls === rs;
      } else if (lv === null && rv === null) {
        eq = true;
      } else {
        eq = toNum(lv) === toNum(rv);
      }
      return op === '=' ? eq : !eq;
    }
    if (lv === null || rv === null) return false;
    let ln: number;
    let rn: number;
    try {
      ln = toNum(lv);
      rn = toNum(rv);
    } catch {
      return false;
    }
    if (op === '<') return ln < rn;
    if (op === '<=') return ln <= rn;
    if (op === '>') return ln > rn;
    return ln >= rn;
  }
  const ln = toNum(lv);
  const rn = toNum(rv);
  let res: number;
  if (op === '+') res = ln + rn;
  else if (op === '-') res = ln - rn;
  else if (op === '*') res = ln * rn;
  else if (op === '/') {
    if (rn === 0) throw new EvalError('Division by zero');
    res = ln / rn;
  } else {
    res = Math.pow(ln, rn);
  }
  if (!Number.isFinite(res)) throw new EvalError('Result is not a finite number');
  return res;
}

export function evaluatePivotFormula(
  ast: PivotAstNode,
  resolveAgg: (field: string, agg: PivotAggFn) => number | null,
  rowContext?: PivotRowFilterContext,
): PivotFormulaEvalResult {
  const evalScalarCall = (fn: string, args: PivotAstNode[], evalArg: (n: PivotAstNode) => RuntimeVal): RuntimeVal => {
    switch (fn) {
      case 'IF': {
        const cond = toBool(evalArg(args[0]));
        if (cond) return evalArg(args[1]);
        return args.length >= 3 ? evalArg(args[2]) : false;
      }
      case 'IFERROR': {
        try {
          const v = evalArg(args[0]);
          if (typeof v === 'number' && !Number.isFinite(v)) {
            return evalArg(args[1]);
          }
          return v;
        } catch {
          return evalArg(args[1]);
        }
      }
      case 'COALESCE': {
        for (const arg of args) {
          try {
            const v = evalArg(arg);
            if (v !== null && v !== undefined && v !== '') return v;
          } catch {
            // try next argument
          }
        }
        return null;
      }
      case 'AND':
        for (const arg of args) {
          if (!toBool(evalArg(arg))) return false;
        }
        return true;
      case 'OR':
        for (const arg of args) {
          if (toBool(evalArg(arg))) return true;
        }
        return false;
      case 'NOT':
        return !toBool(evalArg(args[0]));
      case 'ABS':
        return Math.abs(toNum(evalArg(args[0])));
      case 'ROUND': {
        const x = toNum(evalArg(args[0]));
        const d = args.length >= 2 ? toNum(evalArg(args[1])) : 0;
        return roundTo(x, d, 'round');
      }
      case 'ROUNDUP': {
        const x = toNum(evalArg(args[0]));
        const d = args.length >= 2 ? toNum(evalArg(args[1])) : 0;
        return roundTo(x, d, 'up');
      }
      case 'ROUNDDOWN': {
        const x = toNum(evalArg(args[0]));
        const d = args.length >= 2 ? toNum(evalArg(args[1])) : 0;
        return roundTo(x, d, 'down');
      }
      case 'INT':
      case 'FLOOR':
        return Math.floor(toNum(evalArg(args[0])));
      case 'CEIL':
      case 'CEILING':
        return Math.ceil(toNum(evalArg(args[0])));
      case 'MOD': {
        const a = toNum(evalArg(args[0]));
        const b = toNum(evalArg(args[1]));
        if (b === 0) throw new EvalError('Division by zero');
        return a - b * Math.floor(a / b);
      }
      case 'SQRT': {
        const a = toNum(evalArg(args[0]));
        if (a < 0) throw new EvalError('Square root of negative number');
        return Math.sqrt(a);
      }
      case 'POW': {
        const a = toNum(evalArg(args[0]));
        const b = toNum(evalArg(args[1]));
        const r = Math.pow(a, b);
        if (!Number.isFinite(r)) throw new EvalError('Result is not a finite number');
        return r;
      }
      default:
        throw new EvalError(`Unknown function "${fn}"`);
    }
  };

  const evalRowNode = (node: PivotAstNode, rowIdx: number, ctx: PivotRowFilterContext): RuntimeVal => {
    switch (node.type) {
      case 'number':
        return node.value;
      case 'string':
        return node.value;
      case 'boolean':
        return node.value;
      case 'field':
        return cellToRuntimeVal(ctx.getCell(rowIdx, node.name));
      case 'unary': {
        const val = toNum(evalRowNode(node.expr, rowIdx, ctx));
        return node.op === '-' ? -val : val;
      }
      case 'binary':
        return evalBinaryOp(
          node.op,
          evalRowNode(node.left, rowIdx, ctx),
          evalRowNode(node.right, rowIdx, ctx),
        );
      case 'call':
        if (!KNOWN_SCALAR_FNS.has(node.name)) {
          throw new EvalError(`Cannot use ${node.name}() inside a row condition`);
        }
        return evalScalarCall(node.name, node.args, (n) => evalRowNode(n, rowIdx, ctx));
    }
  };

  const aggregateExprForRows = (
    targetNode: PivotAstNode,
    aggFn: PivotAggFn,
    rowIndices: number[],
    ctx: PivotRowFilterContext,
  ): number | null => {
    if (targetNode.type === 'field') {
      if (rowIndices.length === 0) {
        return aggFn === 'sum' || aggFn === 'count' || aggFn === 'counta' || aggFn === 'distinct'
          ? 0
          : null;
      }
      const res = ctx.aggregateMatching(targetNode.name, aggFn, rowIndices);
      if (res === null && aggFn === 'sum') return 0;
      return res;
    }
    if (rowIndices.length === 0) {
      return aggFn === 'sum' ? 0 : null;
    }
    const nums: number[] = [];
    for (const ri of rowIndices) {
      const v = evalRowNode(targetNode, ri, ctx);
      if (v === null || v === undefined || v === '') continue;
      nums.push(toNum(v));
    }
    if (nums.length === 0) return aggFn === 'sum' ? 0 : null;
    if (aggFn === 'sum') return nums.reduce((s, x) => s + x, 0);
    if (aggFn === 'average') return nums.reduce((s, x) => s + x, 0) / nums.length;
    if (aggFn === 'min') return arrayMin(nums);
    if (aggFn === 'max') return arrayMax(nums);
    return null;
  };

  const filterRowsByPairs = (
    pairs: { field: string; criteria: RuntimeVal }[],
    ctx: PivotRowFilterContext,
  ): number[] => {
    const matched: number[] = [];
    for (let ri = 0; ri < ctx.rowCount; ri++) {
      let ok = true;
      for (const p of pairs) {
        if (!matchesPivotCriteria(ctx.getCell(ri, p.field), p.criteria)) {
          ok = false;
          break;
        }
      }
      if (ok) matched.push(ri);
    }
    return matched;
  };

  const filterRowsByCondition = (
    condNode: PivotAstNode,
    ctx: PivotRowFilterContext,
  ): number[] => {
    const matched: number[] = [];
    for (let ri = 0; ri < ctx.rowCount; ri++) {
      let ok = false;
      try {
        ok = toBool(evalRowNode(condNode, ri, ctx));
      } catch {
        ok = false;
      }
      if (ok) matched.push(ri);
    }
    return matched;
  };

  const evalNode = (node: PivotAstNode): RuntimeVal => {
    switch (node.type) {
      case 'number':
        return node.value;
      case 'string':
        return node.value;
      case 'boolean':
        return node.value;
      case 'field':
        return resolveAgg(node.name, 'sum');
      case 'unary': {
        const val = toNum(evalNode(node.expr));
        return node.op === '-' ? -val : val;
      }
      case 'binary':
        return evalBinaryOp(node.op, evalNode(node.left), evalNode(node.right));
      case 'call': {
        const fn = node.name;
        const aggFn = AGG_FN_MAP[fn];
        if (aggFn) {
          if (node.args.length === 1 && node.args[0].type === 'field') {
            return resolveAgg(node.args[0].name, aggFn);
          }
          const vals = node.args.map((a) => evalNode(a));
          const nums = vals
            .filter((v) => v !== null && v !== undefined)
            .map((v) => toNum(v));
          if (nums.length === 0) return null;
          if (aggFn === 'sum') return nums.reduce((s, x) => s + x, 0);
          if (aggFn === 'average') return nums.reduce((s, x) => s + x, 0) / nums.length;
          if (aggFn === 'min') return arrayMin(nums);
          if (aggFn === 'max') return arrayMax(nums);
          if (aggFn === 'product') return nums.reduce((p, x) => p * x, 1);
          return null;
        }

        if (fn in ROW_FILTER_TARGET_IFS_MAP) {
          if (!rowContext) {
            throw new EvalError(`${fn}() requires row-level data context`);
          }
          const aggFn = ROW_FILTER_TARGET_IFS_MAP[fn];
          const pairs: { field: string; criteria: RuntimeVal }[] = [];
          for (let i = 1; i < node.args.length; i += 2) {
            const fieldArg = node.args[i];
            if (fieldArg.type !== 'field') {
              throw new EvalError(`${fn}() filter field must be wrapped in [brackets]`);
            }
            pairs.push({ field: fieldArg.name, criteria: evalNode(node.args[i + 1]) });
          }
          const matched = filterRowsByPairs(pairs, rowContext);
          return aggregateExprForRows(node.args[0], aggFn, matched, rowContext);
        }

        if (fn in ROW_FILTER_SINGLE_IF_MAP) {
          if (!rowContext) {
            throw new EvalError(`${fn}() requires row-level data context`);
          }
          const aggFn = ROW_FILTER_SINGLE_IF_MAP[fn];
          if (node.args.length === 2 && isRowConditionExpr(node.args[1])) {
            const matched = filterRowsByCondition(node.args[1], rowContext);
            return aggregateExprForRows(node.args[0], aggFn, matched, rowContext);
          }
          const targetArg = node.args[0];
          if (targetArg.type !== 'field') {
            throw new EvalError(`${fn}() target must be a [Field]`);
          }
          if (node.args.length === 2) {
            const matched = filterRowsByPairs(
              [{ field: targetArg.name, criteria: evalNode(node.args[1]) }],
              rowContext,
            );
            return aggregateExprForRows(targetArg, aggFn, matched, rowContext);
          }
          const critFieldArg = node.args[1];
          if (critFieldArg.type !== 'field') {
            throw new EvalError(`${fn}() filter field must be wrapped in [brackets]`);
          }
          const matched = filterRowsByPairs(
            [{ field: critFieldArg.name, criteria: evalNode(node.args[2]) }],
            rowContext,
          );
          return aggregateExprForRows(targetArg, aggFn, matched, rowContext);
        }

        if (fn === 'COUNTIFS') {
          if (!rowContext) {
            throw new EvalError('COUNTIFS() requires row-level data context');
          }
          const pairs: { field: string; criteria: RuntimeVal }[] = [];
          for (let i = 0; i < node.args.length; i += 2) {
            const fieldArg = node.args[i];
            if (fieldArg.type !== 'field') {
              throw new EvalError('COUNTIFS() filter field must be wrapped in [brackets]');
            }
            pairs.push({ field: fieldArg.name, criteria: evalNode(node.args[i + 1]) });
          }
          return filterRowsByPairs(pairs, rowContext).length;
        }

        if (fn === 'COUNTIF') {
          if (!rowContext) {
            throw new EvalError('COUNTIF() requires row-level data context');
          }
          if (node.args.length === 1) {
            return filterRowsByCondition(node.args[0], rowContext).length;
          }
          const critFieldArg = node.args[0];
          if (critFieldArg.type !== 'field') {
            throw new EvalError('COUNTIF() filter field must be wrapped in [brackets]');
          }
          return filterRowsByPairs(
            [{ field: critFieldArg.name, criteria: evalNode(node.args[1]) }],
            rowContext,
          ).length;
        }

        return evalScalarCall(fn, node.args, evalNode);
      }
    }
  };

  try {
    const out = evalNode(ast);
    if (out === null || out === undefined) {
      return { ok: true, value: null };
    }
    if (typeof out === 'number') {
      if (!Number.isFinite(out)) {
        return { ok: false, error: 'Result is not a finite number' };
      }
      return { ok: true, value: out };
    }
    if (typeof out === 'boolean') {
      return { ok: true, value: out ? 1 : 0 };
    }
    const trimmed = out.trim();
    if (trimmed === '') return { ok: true, value: null, displayText: '' };
    const maybeNum = Number(trimmed);
    if (Number.isFinite(maybeNum) && /^-?\d+(\.\d+)?$/.test(trimmed)) {
      return { ok: true, value: maybeNum };
    }
    return { ok: true, value: null, displayText: out };
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : 'Calculation error' };
  }
}
