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
        if (!AGG_FN_MAP[upper] && !KNOWN_SCALAR_FNS.has(upper)) {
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

function toNum(v: RuntimeVal): number {
  if (v === null || v === undefined) return 0;
  if (typeof v === 'number') {
    if (!Number.isFinite(v)) throw new EvalError('Invalid number');
    return v;
  }
  if (typeof v === 'boolean') return v ? 1 : 0;
  const cleaned = v.trim().replace(/,/g, '').replace(/^\$/, '');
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
  else r = Math.round(scaled);
  const res = r / factor;
  if (!Number.isFinite(res)) throw new EvalError('Numeric overflow');
  return res;
}

export function evaluatePivotFormula(
  ast: PivotAstNode,
  resolveAgg: (field: string, agg: PivotAggFn) => number | null,
): PivotFormulaEvalResult {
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
      case 'binary': {
        if (
          node.op === '=' ||
          node.op === '<>' ||
          node.op === '!=' ||
          node.op === '<' ||
          node.op === '<=' ||
          node.op === '>' ||
          node.op === '>='
        ) {
          const lv = evalNode(node.left);
          const rv = evalNode(node.right);
          if (node.op === '=' || node.op === '<>' || node.op === '!=') {
            let eq: boolean;
            if (typeof lv === 'string' && typeof rv === 'string') {
              eq = lv.toLowerCase() === rv.toLowerCase();
            } else {
              eq = toNum(lv) === toNum(rv);
            }
            return node.op === '=' ? eq : !eq;
          }
          const ln = toNum(lv);
          const rn = toNum(rv);
          if (node.op === '<') return ln < rn;
          if (node.op === '<=') return ln <= rn;
          if (node.op === '>') return ln > rn;
          return ln >= rn;
        }
        const ln = toNum(evalNode(node.left));
        const rn = toNum(evalNode(node.right));
        let res: number;
        if (node.op === '+') res = ln + rn;
        else if (node.op === '-') res = ln - rn;
        else if (node.op === '*') res = ln * rn;
        else if (node.op === '/') {
          if (rn === 0) throw new EvalError('Division by zero');
          res = ln / rn;
        } else {
          res = Math.pow(ln, rn);
        }
        if (!Number.isFinite(res)) throw new EvalError('Result is not a finite number');
        return res;
      }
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
          if (aggFn === 'min') return Math.min(...nums);
          if (aggFn === 'max') return Math.max(...nums);
          if (aggFn === 'product') return nums.reduce((p, x) => p * x, 1);
          return null;
        }

        switch (fn) {
          case 'IF': {
            const cond = toBool(evalNode(node.args[0]));
            if (cond) return evalNode(node.args[1]);
            return node.args.length >= 3 ? evalNode(node.args[2]) : false;
          }
          case 'IFERROR': {
            try {
              const v = evalNode(node.args[0]);
              if (typeof v === 'number' && !Number.isFinite(v)) {
                return evalNode(node.args[1]);
              }
              return v;
            } catch {
              return evalNode(node.args[1]);
            }
          }
          case 'COALESCE': {
            for (const arg of node.args) {
              try {
                const v = evalNode(arg);
                if (v !== null && v !== undefined && v !== '') return v;
              } catch {
                // try next argument
              }
            }
            return null;
          }
          case 'AND':
            for (const arg of node.args) {
              if (!toBool(evalNode(arg))) return false;
            }
            return true;
          case 'OR':
            for (const arg of node.args) {
              if (toBool(evalNode(arg))) return true;
            }
            return false;
          case 'NOT':
            return !toBool(evalNode(node.args[0]));
          case 'ABS':
            return Math.abs(toNum(evalNode(node.args[0])));
          case 'ROUND': {
            const x = toNum(evalNode(node.args[0]));
            const d = node.args.length >= 2 ? toNum(evalNode(node.args[1])) : 0;
            return roundTo(x, d, 'round');
          }
          case 'ROUNDUP': {
            const x = toNum(evalNode(node.args[0]));
            const d = node.args.length >= 2 ? toNum(evalNode(node.args[1])) : 0;
            return roundTo(x, d, 'up');
          }
          case 'ROUNDDOWN': {
            const x = toNum(evalNode(node.args[0]));
            const d = node.args.length >= 2 ? toNum(evalNode(node.args[1])) : 0;
            return roundTo(x, d, 'down');
          }
          case 'INT':
            return Math.floor(toNum(evalNode(node.args[0])));
          case 'FLOOR':
            return Math.floor(toNum(evalNode(node.args[0])));
          case 'CEIL':
          case 'CEILING':
            return Math.ceil(toNum(evalNode(node.args[0])));
          case 'MOD': {
            const a = toNum(evalNode(node.args[0]));
            const b = toNum(evalNode(node.args[1]));
            if (b === 0) throw new EvalError('Division by zero');
            return a % b;
          }
          case 'SQRT': {
            const a = toNum(evalNode(node.args[0]));
            if (a < 0) throw new EvalError('Square root of negative number');
            return Math.sqrt(a);
          }
          case 'POW': {
            const a = toNum(evalNode(node.args[0]));
            const b = toNum(evalNode(node.args[1]));
            const r = Math.pow(a, b);
            if (!Number.isFinite(r)) throw new EvalError('Result is not a finite number');
            return r;
          }
          default:
            throw new EvalError(`Unknown function "${fn}"`);
        }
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
