import type { EvalValue, NamedFunction } from './types';

export type LambdaTokenType =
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

export interface LambdaToken {
  type: LambdaTokenType;
  value: string;
}

export type EvalMatrix = EvalValue[][];

const MAX_ARRAY_CELLS = 50000;
const MAX_LAMBDA_DEPTH = 32;
const MAX_LAMBDA_STEPS = 200000;
const MAX_AST_CACHE_SIZE = 200;

const CELL_REF_NAME_RE = /^\$?[A-Za-z]{1,3}\$?[1-9][0-9]*$/;
const LAMBDA_KEYWORDS = new Set([
  'LET',
  'LAMBDA',
  'ISOMITTED',
  'MAP',
  'REDUCE',
  'SCAN',
  'BYROW',
  'BYCOL',
  'MAKEARRAY',
]);

export function isLambdaKeyword(upperName: string): boolean {
  return LAMBDA_KEYWORDS.has(upperName);
}

// --- AST ---

type ExprNode =
  | { kind: 'literal'; value: EvalValue }
  | { kind: 'omitted' }
  | { kind: 'array'; rows: ExprNode[][] }
  | { kind: 'ref'; ref: string }
  | { kind: 'range'; start: string; end: string }
  | { kind: 'spill'; ref: string }
  | { kind: 'struct'; tableName: string; spec: string }
  | { kind: 'ident'; name: string }
  | { kind: 'unary'; op: '+' | '-'; expr: ExprNode }
  | { kind: 'percent'; expr: ExprNode }
  | { kind: 'binary'; op: string; left: ExprNode; right: ExprNode }
  | { kind: 'call'; name: string; args: ExprNode[] }
  | { kind: 'invoke'; callee: ExprNode; args: ExprNode[] };

interface LexicalScope {
  parent: LexicalScope | null;
  bindings: Map<string, RuntimeValue>;
}

type RuntimeValue =
  | { kind: 'matrix'; matrix: EvalMatrix }
  | { kind: 'omitted' }
  | {
      kind: 'lambda';
      params: string[];
      body: ExprNode;
      closure: LexicalScope | null;
    }
  | {
      kind: 'named-fn';
      fn: NamedFunction;
    }
  | {
      kind: 'builtin-eta';
      name: string;
    };

export interface LambdaHostContext {
  tokenize: (input: string) => LambdaToken[];
  evalRange: (startRef: string, endRef: string) => EvalMatrix;
  evalCellRef: (ref: string) => EvalValue;
  evalSpillRef: (ref: string) => EvalMatrix;
  evalStructuredRef: (tableName: string, spec: string) => EvalMatrix;
  evalNamedRange: (rangeName: string) => EvalMatrix;
  hasTable: (name: string) => boolean;
  hasNamedRange: (upperName: string) => boolean;
  callBuiltin: (name: string, args: EvalMatrix[]) => EvalMatrix;
  isBuiltinFunction: (upperName: string) => boolean;
  callPivotBy: (params: {
    rowFields?: EvalMatrix;
    colFields?: EvalMatrix;
    values?: EvalMatrix;
    fnName: string;
    fieldHeaders?: EvalMatrix;
    rowTotalDepth?: EvalMatrix;
    rowSortOrder?: EvalMatrix;
    colTotalDepth?: EvalMatrix;
    colSortOrder?: EvalMatrix;
    filterArray?: EvalMatrix;
    relativeTo?: EvalMatrix;
  }) => EvalMatrix;
  isPivotByAggregator: (upperName: string) => boolean;
  namedFunctions: Map<string, NamedFunction> | null;
  // Shared coercions & broadcasting from formulaEngine for 100% parity
  isErrorValue: (v: EvalValue) => v is { error: string };
  toNumber: (v: EvalValue) => number;
  toString: (v: EvalValue) => string;
  toBool: (v: EvalValue) => boolean;
  compareValues: (a: EvalValue, b: EvalValue) => number;
  addSubScalar: (op: '+' | '-', lv: EvalValue, rv: EvalValue) => EvalValue;
  broadcastUnary: (m: EvalMatrix, fn: (v: EvalValue) => EvalValue) => EvalMatrix;
  broadcastBinary: (
    a: EvalMatrix,
    b: EvalMatrix,
    fn: (lv: EvalValue, rv: EvalValue) => EvalValue,
  ) => EvalMatrix;
  broadcastArgs: (args: EvalMatrix[], fn: (vals: EvalValue[]) => EvalValue) => EvalMatrix;
  hstackMatrices: (matrices: EvalMatrix[]) => EvalMatrix;
  vstackMatrices: (matrices: EvalMatrix[]) => EvalMatrix;
}

const astCache = new Map<string, ExprNode>();

function cacheAst(body: string, node: ExprNode) {
  if (astCache.has(body)) {
    astCache.delete(body);
  } else if (astCache.size >= MAX_AST_CACHE_SIZE) {
    const firstKey = astCache.keys().next().value;
    if (firstKey !== undefined) astCache.delete(firstKey);
  }
  astCache.set(body, node);
}

function scalarMatrix(v: EvalValue): EvalMatrix {
  return [[v]];
}

function matrixScalar(m: EvalMatrix): EvalValue {
  if (m.length === 0 || m[0].length === 0) return null;
  return m[0][0];
}

function isMultiCell(m: EvalMatrix): boolean {
  return m.length > 1 || (m[0]?.length ?? 0) > 1;
}

function matrixFlatten(m: EvalMatrix): EvalValue[] {
  const out: EvalValue[] = [];
  for (const row of m) {
    for (const v of row) out.push(v);
  }
  return out;
}

function lookupScope(scope: LexicalScope | null, upperName: string): RuntimeValue | undefined {
  let cur = scope;
  while (cur) {
    if (cur.bindings.has(upperName)) return cur.bindings.get(upperName);
    cur = cur.parent;
  }
  return undefined;
}

function extendScope(
  parent: LexicalScope | null,
  entries: Array<[string, RuntimeValue]>,
): LexicalScope {
  const bindings = new Map<string, RuntimeValue>();
  for (const [k, v] of entries) {
    bindings.set(k.toUpperCase(), v);
  }
  return { parent, bindings };
}

function isValidParamName(upper: string): boolean {
  if (!upper) return false;
  if (upper === 'TRUE' || upper === 'FALSE') return false;
  if (!/^[A-Z_][A-Z0-9_.]*$/.test(upper)) return false;
  if (CELL_REF_NAME_RE.test(upper)) return false;
  return true;
}

// --- Parser ---

function createParser(tokens: LambdaToken[], startPos = 0) {
  let pos = startPos;
  const peek = (): LambdaToken => tokens[pos] ?? { type: 'eof', value: '' };
  const consume = (): LambdaToken => tokens[pos++] ?? { type: 'eof', value: '' };

  const parseComparison = (): ExprNode => {
    let left = parseConcat();
    while (peek().type === 'op' && ['=', '<>', '<', '>', '<=', '>='].includes(peek().value)) {
      const op = consume().value;
      const right = parseConcat();
      left = { kind: 'binary', op, left, right };
    }
    return left;
  };

  const parseConcat = (): ExprNode => {
    let left = parseAddSub();
    while (peek().type === 'op' && peek().value === '&') {
      consume();
      const right = parseAddSub();
      left = { kind: 'binary', op: '&', left, right };
    }
    return left;
  };

  const parseAddSub = (): ExprNode => {
    let left = parseMulDiv();
    while (peek().type === 'op' && (peek().value === '+' || peek().value === '-')) {
      const op = consume().value;
      const right = parseMulDiv();
      left = { kind: 'binary', op, left, right };
    }
    return left;
  };

  const parseMulDiv = (): ExprNode => {
    let left = parsePower();
    while (peek().type === 'op' && (peek().value === '*' || peek().value === '/')) {
      const op = consume().value;
      const right = parsePower();
      left = { kind: 'binary', op, left, right };
    }
    return left;
  };

  const parsePower = (): ExprNode => {
    let left = parseUnary();
    if (peek().type === 'op' && peek().value === '^') {
      consume();
      const right = parsePower();
      left = { kind: 'binary', op: '^', left, right };
    }
    return left;
  };

  const parseUnary = (): ExprNode => {
    if (peek().type === 'op' && (peek().value === '-' || peek().value === '+')) {
      const op = consume().value as '+' | '-';
      return { kind: 'unary', op, expr: parseUnary() };
    }
    return parsePostfix();
  };

  const parseArgList = (): ExprNode[] => {
    const args: ExprNode[] = [];
    if (peek().type === 'rparen') {
      consume();
      return args;
    }
    while (peek().type !== 'eof') {
      const cur = peek();
      if (cur.type === 'comma') {
        args.push({ kind: 'omitted' });
        consume();
        if (peek().type === 'rparen') {
          args.push({ kind: 'omitted' });
          break;
        }
        continue;
      }
      if (cur.type === 'rparen') {
        args.push({ kind: 'omitted' });
        break;
      }
      args.push(parseComparison());
      if (peek().type === 'comma') {
        consume();
        if (peek().type === 'rparen') {
          args.push({ kind: 'omitted' });
          break;
        }
        continue;
      }
      break;
    }
    if (peek().type !== 'rparen') throw new Error('#ERROR!');
    consume();
    return args;
  };

  const parsePostfix = (): ExprNode => {
    let expr = parsePrimary();
    while (true) {
      if (peek().type === 'percent') {
        consume();
        expr = { kind: 'percent', expr };
      } else if (peek().type === 'lparen') {
        consume();
        const args = parseArgList();
        expr = { kind: 'invoke', callee: expr, args };
      } else {
        break;
      }
    }
    return expr;
  };

  const parseArrayLiteral = (): ExprNode => {
    consume(); // {
    const rows: ExprNode[][] = [];
    let currentRow: ExprNode[] = [];
    if (peek().type !== 'rbrace') {
      while (true) {
        currentRow.push(parseComparison());
        if (peek().type === 'comma') {
          consume();
        } else if (peek().type === 'semicolon') {
          consume();
          rows.push(currentRow);
          currentRow = [];
        } else {
          break;
        }
      }
      rows.push(currentRow);
    }
    if (peek().type !== 'rbrace') throw new Error('#ERROR!');
    consume(); // }
    return { kind: 'array', rows };
  };

  const parsePrimary = (): ExprNode => {
    const tok = peek();
    if (tok.type === 'number') {
      consume();
      return { kind: 'literal', value: Number(tok.value) };
    }
    if (tok.type === 'string') {
      consume();
      return { kind: 'literal', value: tok.value };
    }
    if (tok.type === 'bool') {
      consume();
      return { kind: 'literal', value: tok.value === 'TRUE' };
    }
    if (tok.type === 'lbrace') {
      return parseArrayLiteral();
    }
    if (tok.type === 'ref') {
      consume();
      if (peek().type === 'colon' && tokens[pos + 1]?.type === 'ref') {
        consume(); // :
        const end = consume().value;
        return { kind: 'range', start: tok.value, end };
      }
      if (peek().type === 'hash') {
        consume(); // #
        return { kind: 'spill', ref: tok.value };
      }
      return { kind: 'ref', ref: tok.value };
    }
    if (tok.type === 'structref') {
      const spec = consume().value;
      return { kind: 'struct', tableName: '', spec };
    }
    if (tok.type === 'ident') {
      const name = consume().value.toUpperCase();
      if (peek().type === 'structref') {
        const spec = consume().value;
        return { kind: 'struct', tableName: name, spec };
      }
      if (peek().type === 'lparen') {
        consume();
        const args = parseArgList();
        return { kind: 'call', name, args };
      }
      return { kind: 'ident', name };
    }
    if (tok.type === 'lparen') {
      consume();
      const expr = parseComparison();
      if (peek().type !== 'rparen') throw new Error('#ERROR!');
      consume();
      return expr;
    }
    throw new Error('#ERROR!');
  };

  return {
    parseExpression: parsePostfix,
    parseFull: (): ExprNode => {
      const node = parseComparison();
      if (peek().type !== 'eof') throw new Error('#ERROR!');
      return node;
    },
    getPos: () => pos,
  };
}

/**
 * Validates the syntax of a Named Function body expression without evaluating cell values.
 * Returns null if valid, or a short plain-English error message if invalid.
 */
export function validateLambdaBodySyntax(
  body: string,
  tokenizeFn: (input: string) => LambdaToken[],
): string | null {
  const trimmed = body.trim();
  const src = trimmed.startsWith('=') ? trimmed.slice(1).trim() : trimmed;
  if (!src) return 'Enter a formula expression.';
  let tokens: LambdaToken[];
  try {
    tokens = tokenizeFn(src);
  } catch {
    return 'Formula contains an invalid character or unclosed bracket.';
  }
  try {
    const parser = createParser(tokens, 0);
    parser.parseFull();
    return null;
  } catch {
    return 'Formula syntax is incomplete or invalid. Check parentheses, commas, and quotes.';
  }
}

function parseBodyCached(
  body: string,
  tokenizeFn: (input: string) => LambdaToken[],
): ExprNode {
  const cached = astCache.get(body);
  if (cached) {
    // Refresh position for true LRU eviction
    astCache.delete(body);
    astCache.set(body, cached);
    return cached;
  }
  const tokens = tokenizeFn(body);
  const parser = createParser(tokens, 0);
  const node = parser.parseFull();
  cacheAst(body, node);
  return node;
}

// --- Evaluator ---

interface EvalState {
  steps: number;
  depth: number;
  activeNamedFns: Set<string>;
}

function checkStep(state: EvalState) {
  state.steps++;
  if (state.steps > MAX_LAMBDA_STEPS) {
    throw new Error('#NUM!');
  }
}

const OMITTED_VALUE: RuntimeValue = { kind: 'omitted' };

function scalarRuntime(v: EvalValue): RuntimeValue {
  return { kind: 'matrix', matrix: [[v]] };
}

function unwrapMatrix(val: RuntimeValue): EvalMatrix {
  if (val.kind === 'matrix') return val.matrix;
  if (val.kind === 'omitted') return scalarMatrix(null);
  // Prevent uncalled lambda / function references from leaking into cells or operators
  return scalarMatrix({ error: '#CALC!' });
}

function resolveCallable(
  node: ExprNode,
  scope: LexicalScope | null,
  ctx: LambdaHostContext,
  state: EvalState,
): RuntimeValue {
  if (node.kind === 'ident') {
    const upper = node.name.toUpperCase();
    const bound = lookupScope(scope, upper);
    if (bound) {
      if (bound.kind === 'lambda' || bound.kind === 'named-fn' || bound.kind === 'builtin-eta') {
        return bound;
      }
      throw new Error('#VALUE!');
    }
    const nf = ctx.namedFunctions?.get(upper);
    if (nf) {
      return { kind: 'named-fn', fn: nf };
    }
    if (!isLambdaKeyword(upper) && ctx.isBuiltinFunction(upper)) {
      return { kind: 'builtin-eta', name: upper };
    }
    throw new Error('#NAME?');
  }
  const evaluated = evalNode(node, scope, ctx, state);
  if (
    evaluated.kind === 'lambda' ||
    evaluated.kind === 'named-fn' ||
    evaluated.kind === 'builtin-eta'
  ) {
    return evaluated;
  }
  throw new Error('#VALUE!');
}

function invokeCallable(
  callee: RuntimeValue,
  args: RuntimeValue[],
  ctx: LambdaHostContext,
  state: EvalState,
): RuntimeValue {
  if (state.depth >= MAX_LAMBDA_DEPTH) {
    throw new Error('#CALC!');
  }
  checkStep(state);

  if (callee.kind === 'lambda') {
    const { params, body, closure } = callee;
    if (args.length > params.length) {
      throw new Error('#VALUE!');
    }
    const bindings = new Map<string, RuntimeValue>();
    for (let i = 0; i < params.length; i++) {
      bindings.set(params[i], i < args.length ? args[i] : OMITTED_VALUE);
    }
    const nextScope: LexicalScope = { parent: closure, bindings };
    state.depth++;
    try {
      return evalNode(body, nextScope, ctx, state);
    } finally {
      state.depth--;
    }
  }

  if (callee.kind === 'named-fn') {
    const fn = callee.fn;
    const upper = fn.name.toUpperCase();
    if (state.activeNamedFns.has(upper)) {
      // Disallow direct/mutual recursion to guarantee termination and avoid tab freezes
      throw new Error('#CALC!');
    }
    const requiredCount = fn.params.reduce((acc, p) => acc + (p.optional ? 0 : 1), 0);
    if (args.length < requiredCount || args.length > fn.params.length) {
      throw new Error('#VALUE!');
    }
    const bindings = new Map<string, RuntimeValue>();
    for (let i = 0; i < fn.params.length; i++) {
      bindings.set(fn.params[i].name.toUpperCase(), i < args.length ? args[i] : OMITTED_VALUE);
    }
    const bodyNode = parseBodyCached(fn.body, ctx.tokenize);
    // Named functions are lexically isolated from the caller's LET/LAMBDA params
    const fnScope: LexicalScope = { parent: null, bindings };
    state.depth++;
    state.activeNamedFns.add(upper);
    try {
      return evalNode(bodyNode, fnScope, ctx, state);
    } finally {
      state.activeNamedFns.delete(upper);
      state.depth--;
    }
  }

  if (callee.kind === 'builtin-eta') {
    const matrices = args.map((a) => unwrapMatrix(a));
    return { kind: 'matrix', matrix: ctx.callBuiltin(callee.name, matrices) };
  }

  throw new Error('#VALUE!');
}

function evalNode(
  node: ExprNode,
  scope: LexicalScope | null,
  ctx: LambdaHostContext,
  state: EvalState,
): RuntimeValue {
  checkStep(state);

  switch (node.kind) {
    case 'literal':
      return { kind: 'matrix', matrix: scalarMatrix(node.value) };

    case 'omitted':
      return { kind: 'omitted' };

    case 'ref':
      return { kind: 'matrix', matrix: scalarMatrix(ctx.evalCellRef(node.ref)) };

    case 'range':
      return { kind: 'matrix', matrix: ctx.evalRange(node.start, node.end) };

    case 'spill':
      return { kind: 'matrix', matrix: ctx.evalSpillRef(node.ref) };

    case 'struct':
      return { kind: 'matrix', matrix: ctx.evalStructuredRef(node.tableName, node.spec) };

    case 'ident': {
      const upper = node.name.toUpperCase();
      const bound = lookupScope(scope, upper);
      if (bound !== undefined) return bound;
      if (ctx.hasTable(upper)) {
        return { kind: 'matrix', matrix: ctx.evalStructuredRef(upper, '') };
      }
      if (ctx.hasNamedRange(upper)) {
        return { kind: 'matrix', matrix: ctx.evalNamedRange(upper) };
      }
      throw new Error('#NAME?');
    }

    case 'array': {
      if (node.rows.length === 0) throw new Error('#VALUE!');
      const stackedRows: EvalMatrix[] = node.rows.map((rowExprs) => {
        const mats = rowExprs.map((expr) => unwrapMatrix(evalNode(expr, scope, ctx, state)));
        return ctx.hstackMatrices(mats);
      });
      return { kind: 'matrix', matrix: ctx.vstackMatrices(stackedRows) };
    }

    case 'unary': {
      const m = unwrapMatrix(evalNode(node.expr, scope, ctx, state));
      return {
        kind: 'matrix',
        matrix: ctx.broadcastUnary(m, (v) => {
          if (ctx.isErrorValue(v)) return v;
          return node.op === '-' ? -ctx.toNumber(v) : ctx.toNumber(v);
        }),
      };
    }

    case 'percent': {
      const m = unwrapMatrix(evalNode(node.expr, scope, ctx, state));
      return {
        kind: 'matrix',
        matrix: ctx.broadcastUnary(m, (v) => {
          if (ctx.isErrorValue(v)) return v;
          return ctx.toNumber(v) / 100;
        }),
      };
    }

    case 'binary': {
      const left = unwrapMatrix(evalNode(node.left, scope, ctx, state));
      const right = unwrapMatrix(evalNode(node.right, scope, ctx, state));
      const op = node.op;
      const matrix = ctx.broadcastBinary(left, right, (lv, rv) => {
        if (ctx.isErrorValue(lv)) return lv;
        if (ctx.isErrorValue(rv)) return rv;
        if (op === '=' || op === '<>' || op === '<' || op === '>' || op === '<=' || op === '>=') {
          const cmp = ctx.compareValues(lv, rv);
          if (op === '=') return cmp === 0;
          if (op === '<>') return cmp !== 0;
          if (op === '<') return cmp < 0;
          if (op === '>') return cmp > 0;
          if (op === '<=') return cmp <= 0;
          return cmp >= 0;
        }
        if (op === '&') {
          return ctx.toString(lv) + ctx.toString(rv);
        }
        if (op === '+' || op === '-') {
          return ctx.addSubScalar(op, lv, rv);
        }
        if (op === '*') {
          return ctx.toNumber(lv) * ctx.toNumber(rv);
        }
        if (op === '/') {
          const b = ctx.toNumber(rv);
          if (b === 0) return { error: '#DIV/0!' };
          return ctx.toNumber(lv) / b;
        }
        if (op === '^') {
          const p = Math.pow(ctx.toNumber(lv), ctx.toNumber(rv));
          return Number.isFinite(p) ? p : { error: '#NUM!' };
        }
        throw new Error('#ERROR!');
      });
      return { kind: 'matrix', matrix };
    }

    case 'invoke': {
      const callee = resolveCallable(node.callee, scope, ctx, state);
      const args = node.args.map((a) => evalNode(a, scope, ctx, state));
      return invokeCallable(callee, args, ctx, state);
    }

    case 'call':
      return evalCall(node.name, node.args, scope, ctx, state);
  }
}

function evalCall(
  name: string,
  args: ExprNode[],
  scope: LexicalScope | null,
  ctx: LambdaHostContext,
  state: EvalState,
): RuntimeValue {
  // 1) Check if a local variable (e.g. a lambda parameter or LET binding) shadows this call name
  const localBound = lookupScope(scope, name);
  if (localBound) {
    if (
      localBound.kind === 'lambda' ||
      localBound.kind === 'named-fn' ||
      localBound.kind === 'builtin-eta'
    ) {
      const evaluatedArgs = args.map((a) => evalNode(a, scope, ctx, state));
      return invokeCallable(localBound, evaluatedArgs, ctx, state);
    }
    throw new Error('#VALUE!');
  }

  // 2) LET(name1, val1, [name2, val2, ...], calculation)
  if (name === 'LET') {
    if (args.length < 3 || args.length % 2 === 0) {
      throw new Error('#VALUE!');
    }
    let curScope: LexicalScope | null = scope;
    const seen = new Set<string>();
    for (let i = 0; i < args.length - 1; i += 2) {
      const nameNode = args[i];
      if (nameNode.kind !== 'ident') throw new Error('#VALUE!');
      const paramUpper = nameNode.name.toUpperCase();
      if (!isValidParamName(paramUpper)) throw new Error('#NAME?');
      if (seen.has(paramUpper)) throw new Error('#VALUE!');
      seen.add(paramUpper);
      const val = evalNode(args[i + 1], curScope, ctx, state);
      curScope = extendScope(curScope, [[paramUpper, val]]);
    }
    return evalNode(args[args.length - 1], curScope, ctx, state);
  }

  // 3) LAMBDA([param1, param2, ...], body)
  if (name === 'LAMBDA') {
    if (args.length < 1) throw new Error('#VALUE!');
    const params: string[] = [];
    const seen = new Set<string>();
    for (let i = 0; i < args.length - 1; i++) {
      const pNode = args[i];
      if (pNode.kind !== 'ident') throw new Error('#VALUE!');
      const pUpper = pNode.name.toUpperCase();
      if (!isValidParamName(pUpper)) throw new Error('#NAME?');
      if (seen.has(pUpper)) throw new Error('#VALUE!');
      seen.add(pUpper);
      params.push(pUpper);
    }
    const body = args[args.length - 1];
    if (body.kind === 'omitted') throw new Error('#VALUE!');
    return {
      kind: 'lambda',
      params,
      body,
      closure: scope,
    };
  }

  // 4) ISOMITTED(argument)
  if (name === 'ISOMITTED') {
    if (args.length !== 1) throw new Error('#VALUE!');
    const target = args[0];
    if (target.kind === 'omitted') {
      return { kind: 'matrix', matrix: scalarMatrix(true) };
    }
    if (target.kind === 'ident') {
      const bound = lookupScope(scope, target.name.toUpperCase());
      return { kind: 'matrix', matrix: scalarMatrix(bound?.kind === 'omitted') };
    }
    // Evaluate non-identifier argument to preserve error propagation only if not omitted
    return { kind: 'matrix', matrix: scalarMatrix(false) };
  }

  // 5) MAP(array1, [array2, ...], lambda_or_fn)
  if (name === 'MAP') {
    if (args.length < 2) throw new Error('#VALUE!');
    const callee = resolveCallable(args[args.length - 1], scope, ctx, state);
    const arrays = args.slice(0, -1).map((a) => unwrapMatrix(evalNode(a, scope, ctx, state)));
    let maxRows = 1;
    let maxCols = 1;
    for (const m of arrays) {
      maxRows = Math.max(maxRows, m.length);
      maxCols = Math.max(maxCols, m[0]?.length ?? 0);
    }
    if (maxRows === 0 || maxCols === 0) throw new Error('#VALUE!');
    if (maxRows * maxCols > MAX_ARRAY_CELLS) throw new Error('#NUM!');

    const out: EvalMatrix = [];
    for (let r = 0; r < maxRows; r++) {
      const row: EvalValue[] = [];
      for (let c = 0; c < maxCols; c++) {
        const callArgs: RuntimeValue[] = [];
        let missing = false;
        for (const m of arrays) {
          const mr = m.length;
          const mc = m[0]?.length ?? 0;
          if ((mr !== 1 && r >= mr) || (mc !== 1 && c >= mc)) {
            missing = true;
            break;
          }
          callArgs.push(scalarRuntime(m[mr === 1 ? 0 : r][mc === 1 ? 0 : c]));
        }
        if (missing) {
          row.push({ error: '#N/A' });
          continue;
        }
        const resVal = invokeCallable(callee, callArgs, ctx, state);
        if (resVal.kind === 'lambda' || resVal.kind === 'named-fn' || resVal.kind === 'builtin-eta') {
          row.push({ error: '#CALC!' });
          continue;
        }
        const resMat = unwrapMatrix(resVal);
        if (isMultiCell(resMat)) {
          row.push({ error: '#CALC!' });
          continue;
        }
        row.push(matrixScalar(resMat));
      }
      out.push(row);
    }
    return { kind: 'matrix', matrix: out };
  }

  // 6) REDUCE([initial_value], array, lambda_or_fn)
  if (name === 'REDUCE') {
    if (args.length < 2 || args.length > 3) throw new Error('#VALUE!');
    const hasInit = args.length === 3;
    const callee = resolveCallable(args[args.length - 1], scope, ctx, state);
    const arr = unwrapMatrix(evalNode(args[hasInit ? 1 : 0], scope, ctx, state));
    const flat = matrixFlatten(arr);
    if (!hasInit && flat.length === 0) throw new Error('#VALUE!');
    let acc: RuntimeValue = hasInit
      ? evalNode(args[0], scope, ctx, state)
      : { kind: 'matrix', matrix: scalarMatrix(flat[0]) };
    const startIdx = hasInit ? 0 : 1;
    for (let i = startIdx; i < flat.length; i++) {
      const nextVal: RuntimeValue = { kind: 'matrix', matrix: scalarMatrix(flat[i]) };
      acc = invokeCallable(callee, [acc, nextVal], ctx, state);
    }
    return acc;
  }

  // 7) SCAN([initial_value], array, lambda_or_fn)
  if (name === 'SCAN') {
    if (args.length < 2 || args.length > 3) throw new Error('#VALUE!');
    const hasInit = args.length === 3;
    const callee = resolveCallable(args[args.length - 1], scope, ctx, state);
    const arr = unwrapMatrix(evalNode(args[hasInit ? 1 : 0], scope, ctx, state));
    const rows = arr.length;
    const cols = arr[0]?.length ?? 0;
    if (rows === 0 || cols === 0) throw new Error('#VALUE!');
    if (rows * cols > MAX_ARRAY_CELLS) throw new Error('#NUM!');

    let acc: RuntimeValue = hasInit
      ? evalNode(args[0], scope, ctx, state)
      : { kind: 'matrix', matrix: scalarMatrix(null) };

    const out: EvalMatrix = [];
    for (let r = 0; r < rows; r++) {
      const outRow: EvalValue[] = [];
      for (let c = 0; c < cols; c++) {
        if (!hasInit && r === 0 && c === 0) {
          acc = scalarRuntime(arr[0][0]);
        } else {
          acc = invokeCallable(callee, [acc, scalarRuntime(arr[r][c])], ctx, state);
        }
        if (acc.kind === 'lambda' || acc.kind === 'named-fn' || acc.kind === 'builtin-eta') {
          outRow.push({ error: '#CALC!' });
        } else {
          const mat = unwrapMatrix(acc);
          outRow.push(isMultiCell(mat) ? { error: '#CALC!' } : matrixScalar(mat));
        }
      }
      out.push(outRow);
    }
    return { kind: 'matrix', matrix: out };
  }

  // 8) BYROW(array, lambda_or_fn)
  if (name === 'BYROW') {
    if (args.length !== 2) throw new Error('#VALUE!');
    const arr = unwrapMatrix(evalNode(args[0], scope, ctx, state));
    const callee = resolveCallable(args[1], scope, ctx, state);
    const rows = arr.length;
    if (rows === 0) throw new Error('#VALUE!');
    const out: EvalMatrix = [];
    for (let r = 0; r < rows; r++) {
      const rowMat: EvalMatrix = [arr[r]];
      const resVal = invokeCallable(callee, [{ kind: 'matrix', matrix: rowMat }], ctx, state);
      if (resVal.kind === 'lambda' || resVal.kind === 'named-fn' || resVal.kind === 'builtin-eta') {
        out.push([{ error: '#CALC!' }]);
        continue;
      }
      const resMat = unwrapMatrix(resVal);
      if (isMultiCell(resMat)) {
        out.push([{ error: '#CALC!' }]);
        continue;
      }
      out.push([matrixScalar(resMat)]);
    }
    return { kind: 'matrix', matrix: out };
  }

  // 9) BYCOL(array, lambda_or_fn)
  if (name === 'BYCOL') {
    if (args.length !== 2) throw new Error('#VALUE!');
    const arr = unwrapMatrix(evalNode(args[0], scope, ctx, state));
    const callee = resolveCallable(args[1], scope, ctx, state);
    const rows = arr.length;
    const cols = arr[0]?.length ?? 0;
    if (rows === 0 || cols === 0) throw new Error('#VALUE!');
    const outRow: EvalValue[] = [];
    for (let c = 0; c < cols; c++) {
      const colMat: EvalMatrix = [];
      for (let r = 0; r < rows; r++) {
        colMat.push([arr[r][c]]);
      }
      const resVal = invokeCallable(callee, [{ kind: 'matrix', matrix: colMat }], ctx, state);
      if (resVal.kind === 'lambda' || resVal.kind === 'named-fn' || resVal.kind === 'builtin-eta') {
        outRow.push({ error: '#CALC!' });
        continue;
      }
      const resMat = unwrapMatrix(resVal);
      if (isMultiCell(resMat)) {
        outRow.push({ error: '#CALC!' });
        continue;
      }
      outRow.push(matrixScalar(resMat));
    }
    return { kind: 'matrix', matrix: [outRow] };
  }

  // 10) MAKEARRAY(rows, cols, lambda_or_fn)
  if (name === 'MAKEARRAY') {
    if (args.length !== 3) throw new Error('#VALUE!');
    const rowsVal = matrixScalar(unwrapMatrix(evalNode(args[0], scope, ctx, state)));
    const colsVal = matrixScalar(unwrapMatrix(evalNode(args[1], scope, ctx, state)));
    if (ctx.isErrorValue(rowsVal)) return { kind: 'matrix', matrix: scalarMatrix(rowsVal) };
    if (ctx.isErrorValue(colsVal)) return { kind: 'matrix', matrix: scalarMatrix(colsVal) };
    const rows = Math.floor(ctx.toNumber(rowsVal));
    const cols = Math.floor(ctx.toNumber(colsVal));
    if (!Number.isFinite(rows) || !Number.isFinite(cols) || rows <= 0 || cols <= 0) {
      throw new Error('#VALUE!');
    }
    if (rows * cols > MAX_ARRAY_CELLS) throw new Error('#NUM!');
    const callee = resolveCallable(args[2], scope, ctx, state);
    const out: EvalMatrix = [];
    for (let r = 1; r <= rows; r++) {
      const outRow: EvalValue[] = [];
      for (let c = 1; c <= cols; c++) {
        const resVal = invokeCallable(
          callee,
          [scalarRuntime(r), scalarRuntime(c)],
          ctx,
          state,
        );
        if (resVal.kind === 'lambda' || resVal.kind === 'named-fn' || resVal.kind === 'builtin-eta') {
          outRow.push({ error: '#CALC!' });
        } else {
          const resMat = unwrapMatrix(resVal);
          outRow.push(isMultiCell(resMat) ? { error: '#CALC!' } : matrixScalar(resMat));
        }
      }
      out.push(outRow);
    }
    return { kind: 'matrix', matrix: out };
  }

  // 11) Special lazy control-flow forms inside lambdas / LET / named functions
  if (name === 'IF') {
    if (args.length < 1 || args.length > 3) throw new Error('#VALUE!');
    const cond = unwrapMatrix(evalNode(args[0], scope, ctx, state));
    if (!isMultiCell(cond)) {
      const cv = matrixScalar(cond);
      if (ctx.isErrorValue(cv)) return { kind: 'matrix', matrix: scalarMatrix(cv) };
      const isTrue = typeof cv === 'boolean' ? cv : ctx.toNumber(cv) !== 0;
      if (isTrue) {
        return args.length >= 2 && args[1].kind !== 'omitted'
          ? evalNode(args[1], scope, ctx, state)
          : { kind: 'matrix', matrix: scalarMatrix(true) };
      }
      return args.length >= 3 && args[2].kind !== 'omitted'
        ? evalNode(args[2], scope, ctx, state)
        : { kind: 'matrix', matrix: scalarMatrix(false) };
    }
    const trueMat =
      args.length >= 2 && args[1].kind !== 'omitted'
        ? unwrapMatrix(evalNode(args[1], scope, ctx, state))
        : scalarMatrix(true);
    const falseMat =
      args.length >= 3 && args[2].kind !== 'omitted'
        ? unwrapMatrix(evalNode(args[2], scope, ctx, state))
        : scalarMatrix(false);
    return {
      kind: 'matrix',
      matrix: ctx.broadcastArgs([cond, trueMat, falseMat], ([cv, tv, fv]) => {
        if (ctx.isErrorValue(cv)) return cv;
        return ctx.toBool(cv) ? tv : fv;
      }),
    };
  }

  if (name === 'IFERROR' || name === 'IFNA') {
    if (args.length < 1 || args.length > 2) throw new Error('#VALUE!');
    const isTargetError = (v: EvalValue) =>
      ctx.isErrorValue(v) && (name === 'IFERROR' || v.error === '#N/A');
    let first: EvalMatrix;
    try {
      const res = evalNode(args[0], scope, ctx, state);
      first = res.kind === 'matrix' ? res.matrix : scalarMatrix(res.kind === 'omitted' ? null : { error: '#CALC!' });
    } catch (e) {
      const msg = e instanceof Error ? e.message : '#ERROR!';
      first = scalarMatrix({ error: msg.startsWith('#') ? msg : '#ERROR!' });
    }
    const hasErr = matrixFlatten(first).some(isTargetError);
    if (!hasErr) return { kind: 'matrix', matrix: first };
    const fallback =
      args.length >= 2 && args[1].kind !== 'omitted'
        ? unwrapMatrix(evalNode(args[1], scope, ctx, state))
        : scalarMatrix('');
    return {
      kind: 'matrix',
      matrix: ctx.broadcastBinary(first, fallback, (v, fb) => (isTargetError(v) ? fb : v)),
    };
  }

  if (name === 'IFS') {
    if (args.length === 0 || args.length % 2 !== 0) throw new Error('#VALUE!');
    let scalarMode = true;
    const pairs: Array<{ cond: EvalMatrix; val: EvalMatrix }> = [];
    for (let i = 0; i < args.length; i += 2) {
      const cond = unwrapMatrix(evalNode(args[i], scope, ctx, state));
      if (!isMultiCell(cond) && scalarMode) {
        const cv = matrixScalar(cond);
        if (ctx.isErrorValue(cv)) return { kind: 'matrix', matrix: scalarMatrix(cv) };
        if (ctx.toBool(cv)) {
          return evalNode(args[i + 1], scope, ctx, state);
        }
      } else {
        scalarMode = false;
        const val = unwrapMatrix(evalNode(args[i + 1], scope, ctx, state));
        pairs.push({ cond, val });
      }
    }
    if (scalarMode) return { kind: 'matrix', matrix: scalarMatrix({ error: '#N/A' }) };
    const allMats: EvalMatrix[] = [];
    for (const p of pairs) allMats.push(p.cond, p.val);
    return {
      kind: 'matrix',
      matrix: ctx.broadcastArgs(allMats, (vals) => {
        for (let i = 0; i < vals.length; i += 2) {
          const cv = vals[i];
          if (ctx.isErrorValue(cv)) return cv;
          if (ctx.toBool(cv)) return vals[i + 1];
        }
        return { error: '#N/A' };
      }),
    };
  }

  if (name === 'PIVOTBY') {
    if (args.length < 4) return { kind: 'matrix', matrix: scalarMatrix({ error: '#VALUE!' }) };
    const rawSlots: Array<EvalMatrix | undefined> = [];
    let fnName: string | null = null;
    for (let i = 0; i < args.length; i++) {
      const arg = args[i];
      if (arg.kind === 'omitted') {
        rawSlots.push(undefined);
        continue;
      }
      if (i === 3) {
        if (arg.kind === 'ident' && ctx.isPivotByAggregator(arg.name.toUpperCase())) {
          fnName = arg.name.toUpperCase();
          rawSlots.push(undefined);
          continue;
        }
        const m = unwrapMatrix(evalNode(arg, scope, ctx, state));
        const sc = matrixScalar(m);
        if (ctx.isErrorValue(sc)) return { kind: 'matrix', matrix: scalarMatrix(sc) };
        if (typeof sc === 'string' && ctx.isPivotByAggregator(sc.trim().toUpperCase())) {
          fnName = sc.trim().toUpperCase();
          rawSlots.push(m);
          continue;
        }
        return { kind: 'matrix', matrix: scalarMatrix({ error: '#NAME?' }) };
      }
      rawSlots.push(unwrapMatrix(evalNode(arg, scope, ctx, state)));
    }
    if (!fnName) return { kind: 'matrix', matrix: scalarMatrix({ error: '#VALUE!' }) };
    return {
      kind: 'matrix',
      matrix: ctx.callPivotBy({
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
      }),
    };
  }

  // 12) Workbook-defined Named Function
  const namedFn = ctx.namedFunctions?.get(name);
  if (namedFn) {
    const evaluatedArgs = args.map((a) => evalNode(a, scope, ctx, state));
    return invokeCallable({ kind: 'named-fn', fn: namedFn }, evaluatedArgs, ctx, state);
  }

  // 13) Built-in spreadsheet function
  const argMatrices = args.map((a) => unwrapMatrix(evalNode(a, scope, ctx, state)));
  return { kind: 'matrix', matrix: ctx.callBuiltin(name, argMatrices) };
}

/**
 * Parses and evaluates a lambda keyword call (`LET`, `LAMBDA`, `ISOMITTED`, `MAP`,
 * `REDUCE`, `SCAN`, `BYROW`, `BYCOL`, `MAKEARRAY`) or workbook Named Function call
 * starting at `startPos` (which must point to the `ident` token), including any
 * immediately chained `(args)` invocations such as `LAMBDA(x, x*2)(5)`.
 */
export function evalLambdaCall(
  tokens: LambdaToken[],
  startPos: number,
  ctx: LambdaHostContext,
): { matrix: EvalMatrix; nextPos: number } {
  const parser = createParser(tokens, startPos);
  const node = parser.parseExpression();
  const nextPos = parser.getPos();
  const state: EvalState = { steps: 0, depth: 0, activeNamedFns: new Set() };
  const result = evalNode(node, null, ctx, state);
  return { matrix: unwrapMatrix(result), nextPos };
}
