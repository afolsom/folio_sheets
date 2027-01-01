import type { NamedFunction, NamedFunctionParam, WorkbookData } from './types';

const CELL_REF_RE = /^\$?[A-Za-z]{1,3}\$?[1-9][0-9]*$/;
const IDENT_RE = /^[A-Za-z_][A-Za-z0-9_.]*$/;
const RESERVED_NAMES = new Set(['TRUE', 'FALSE']);

/**
 * Built-in spreadsheet function names that custom named functions cannot shadow.
 * Includes special forms implemented outside FORMULA_DOCS.
 */
const SPECIAL_BUILTINS = new Set([
  'IF',
  'IFERROR',
  'IFNA',
  'IFS',
  'PIVOTBY',
  'LET',
  'LAMBDA',
  'ISOMITTED',
  'MAP',
  'REDUCE',
  'SCAN',
  'BYROW',
  'BYCOL',
  'MAKEARRAY',
  'AVG',
  'CEIL',
  'CONCATENATE',
]);

export function createNamedFunctionId(): string {
  return `nf-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 7)}`;
}

export function normalizeFunctionBody(rawBody: string): string {
  const trimmed = rawBody.trim();
  return trimmed.startsWith('=') ? trimmed.slice(1).trim() : trimmed;
}

export function formatNamedFunctionSignature(
  fn: Pick<NamedFunction, 'name' | 'params'>,
): string {
  const paramsStr = fn.params
    .map((p) => (p.optional ? `[${p.name}]` : p.name))
    .join(', ');
  return `${fn.name || 'FUNC'}(${paramsStr})`;
}

export function validateNamedFunctionName(
  rawName: string,
  existing: NamedFunction[] | undefined,
  ignoreId: string | null | undefined,
  opts?: {
    existingNamedRangeNames?: string[];
    existingTableNames?: string[];
    isBuiltinName?: (upper: string) => boolean;
  },
): string | null {
  const trimmed = rawName.trim();
  if (!trimmed) return 'Enter a name for this function.';
  if (trimmed.length > 64) return 'Name must be 64 characters or fewer.';
  if (!IDENT_RE.test(trimmed)) {
    return 'Start with a letter or underscore, and use only letters, numbers, underscores, or periods.';
  }
  const upper = trimmed.toUpperCase();
  if (RESERVED_NAMES.has(upper)) {
    return `"${trimmed}" is reserved and cannot be used as a function name.`;
  }
  if (CELL_REF_RE.test(trimmed)) {
    return `"${trimmed}" looks like a cell address. Pick a different name.`;
  }
  if (SPECIAL_BUILTINS.has(upper) || opts?.isBuiltinName?.(upper)) {
    return `"${trimmed}" is already a built-in function name.`;
  }
  const conflictFn = (existing ?? []).find(
    (nf) => nf.id !== ignoreId && nf.name.toUpperCase() === upper,
  );
  if (conflictFn) {
    return `A named function called "${conflictFn.name}" already exists.`;
  }
  const conflictRange = opts?.existingNamedRangeNames?.find(
    (n) => n.toUpperCase() === upper,
  );
  if (conflictRange) {
    return `A named range called "${conflictRange}" already uses this name.`;
  }
  const conflictTable = opts?.existingTableNames?.find(
    (n) => n.toUpperCase() === upper,
  );
  if (conflictTable) {
    return `A table called "${conflictTable}" already uses this name.`;
  }
  return null;
}

export function validateNamedFunctionParams(params: NamedFunctionParam[]): {
  error: string | null;
  paramErrors: Record<number, string>;
} {
  const paramErrors: Record<number, string> = {};
  const seen = new Map<string, number>();
  let sawOptional = false;
  let firstError: string | null = null;

  for (let i = 0; i < params.length; i++) {
    const p = params[i];
    const trimmed = p.name.trim();
    if (!trimmed) {
      const msg = 'Enter an argument name or remove it.';
      paramErrors[i] = msg;
      if (!firstError) firstError = msg;
      continue;
    }
    if (!IDENT_RE.test(trimmed)) {
      const msg = 'Use letters, numbers, underscores, or periods (start with a letter or _).';
      paramErrors[i] = msg;
      if (!firstError) firstError = msg;
      continue;
    }
    const upper = trimmed.toUpperCase();
    if (RESERVED_NAMES.has(upper)) {
      const msg = `"${trimmed}" is reserved.`;
      paramErrors[i] = msg;
      if (!firstError) firstError = msg;
      continue;
    }
    if (CELL_REF_RE.test(trimmed)) {
      const msg = `"${trimmed}" looks like a cell address.`;
      paramErrors[i] = msg;
      if (!firstError) firstError = msg;
      continue;
    }
    if (seen.has(upper)) {
      const msg = `Duplicate argument "${trimmed}".`;
      paramErrors[i] = msg;
      if (!firstError) firstError = msg;
      continue;
    }
    seen.set(upper, i);

    if (p.optional) {
      sawOptional = true;
    } else if (sawOptional) {
      const msg = 'Required arguments must come before optional arguments.';
      paramErrors[i] = msg;
      if (!firstError) firstError = msg;
    }
  }

  return { error: firstError, paramErrors };
}

const ETA_HELPER_NAMES = new Set([
  'MAP',
  'REDUCE',
  'SCAN',
  'BYROW',
  'BYCOL',
  'MAKEARRAY',
]);

/**
 * Replaces function-call occurrences matching `oldName(` (case-insensitive)
 * and standalone final-argument eta-lambda references inside
 * MAP/REDUCE/SCAN/BYROW/BYCOL/MAKEARRAY with `newName`, skipping strings,
 * sheet quotes, bracketed table refs, and qualified tokens like `Sheet!NAME(`.
 */
export function renameNamedFunctionInFormula(
  formula: string,
  oldName: string,
  newName: string,
): string {
  if (!formula || !oldName || !newName) return formula;
  const hasLeadingEq = formula.startsWith('=');
  const src = hasLeadingEq ? formula.slice(1) : formula;
  const oldUpper = oldName.toUpperCase();
  if (oldUpper === newName.toUpperCase() && oldName === newName) return formula;

  let out = hasLeadingEq ? '=' : '';
  let i = 0;
  // Track open call stack to identify standalone final-argument eta-lambdas
  const callStack: Array<{ name: string; argIndex: number }> = [];
  let lastIdentUpper = '';
  let lastSigChar = '';

  while (i < src.length) {
    const ch = src[i];

    // String literal
    if (ch === '"') {
      let j = i + 1;
      while (j < src.length) {
        if (src[j] === '"') {
          if (src[j + 1] === '"') j += 2;
          else {
            j++;
            break;
          }
        } else {
          j++;
        }
      }
      out += src.slice(i, j);
      lastIdentUpper = '';
      lastSigChar = '"';
      i = j;
      continue;
    }

    // Quoted sheet name literal
    if (ch === "'") {
      let j = i + 1;
      while (j < src.length) {
        if (src[j] === "'") {
          if (src[j + 1] === "'") j += 2;
          else {
            j++;
            break;
          }
        } else {
          j++;
        }
      }
      out += src.slice(i, j);
      lastIdentUpper = '';
      lastSigChar = "'";
      i = j;
      continue;
    }

    // Bracketed structured table spec
    if (ch === '[') {
      let depth = 1;
      let j = i + 1;
      while (j < src.length && depth > 0) {
        if (src[j] === "'" && j + 1 < src.length && "[]#'@".includes(src[j + 1])) {
          j += 2;
          continue;
        }
        if (src[j] === '[') depth++;
        else if (src[j] === ']') depth--;
        j++;
      }
      out += src.slice(i, j);
      lastIdentUpper = '';
      lastSigChar = ']';
      i = j;
      continue;
    }

    // Identifier token
    if (/[A-Za-z_]/.test(ch)) {
      let j = i + 1;
      while (j < src.length && /[A-Za-z0-9_.]/.test(src[j])) j++;
      const ident = src.slice(i, j);
      const identUpper = ident.toUpperCase();
      const prevCh = i > 0 ? src[i - 1] : '';

      let look = j;
      while (look < src.length && /\s/.test(src[look])) look++;
      const nextCh = src[look] ?? '';

      const isValidPrefix = prevCh !== '!' && prevCh !== '$' && prevCh !== '.';
      const isCallSite = nextCh === '(';
      const topCall = callStack.length > 0 ? callStack[callStack.length - 1] : null;
      const isEtaArg =
        !isCallSite &&
        topCall !== null &&
        ETA_HELPER_NAMES.has(topCall.name) &&
        topCall.argIndex >= 1 &&
        lastSigChar === ',' &&
        nextCh === ')';

      if (isValidPrefix && (isCallSite || isEtaArg) && identUpper === oldUpper) {
        out += newName;
      } else {
        out += ident;
      }
      lastIdentUpper = identUpper;
      lastSigChar = 'A';
      i = j;
      continue;
    }

    if (ch === '(') {
      callStack.push({ name: lastIdentUpper, argIndex: 0 });
      lastIdentUpper = '';
      lastSigChar = '(';
    } else if (ch === ',') {
      if (callStack.length > 0) callStack[callStack.length - 1].argIndex++;
      lastIdentUpper = '';
      lastSigChar = ',';
    } else if (ch === ')') {
      if (callStack.length > 0) callStack.pop();
      lastIdentUpper = '';
      lastSigChar = ')';
    } else if (!/\s/.test(ch)) {
      lastIdentUpper = '';
      lastSigChar = ch;
    }

    out += ch;
    i++;
  }

  return out;
}

export function countNamedFunctionUsages(workbook: WorkbookData, name: string): number {
  const probe = `${name}__nf_probe__`;
  let hits = 0;
  for (const sheet of workbook.sheets) {
    for (const cell of Object.values(sheet.cells)) {
      if (!cell.raw || !cell.raw.startsWith('=')) continue;
      if (renameNamedFunctionInFormula(cell.raw, name, probe) !== cell.raw) {
        hits++;
      }
    }
    for (const t of sheet.tables ?? []) {
      if (!t.calculatedFields) continue;
      for (const cf of Object.values(t.calculatedFields)) {
        if (cf?.formula && renameNamedFunctionInFormula(cf.formula, name, probe) !== cf.formula) {
          hits++;
        }
      }
    }
  }
  for (const nf of workbook.namedFunctions ?? []) {
    if (nf.name.toUpperCase() === name.toUpperCase()) continue;
    if (renameNamedFunctionInFormula(nf.body, name, probe) !== nf.body) {
      hits++;
    }
  }
  return hits;
}

/**
 * Counts how many formulas/calculated fields/other named function bodies
 * reference each named function in a single pass across the workbook.
 */
export function countAllNamedFunctionUsages(workbook: WorkbookData): Map<string, number> {
  const counts = new Map<string, number>();
  const fns = workbook.namedFunctions ?? [];
  if (fns.length === 0) return counts;

  const idByUpper = new Map<string, string>();
  for (const nf of fns) {
    counts.set(nf.id, 0);
    idByUpper.set(nf.name.toUpperCase(), nf.id);
  }

  const recordFormula = (raw: string, excludeFnId?: string) => {
    const src = raw.startsWith('=') ? raw.slice(1) : raw;
    if (!src) return;
    const seen = new Set<string>();
    const callStack: Array<{ name: string; argIndex: number }> = [];
    let lastIdentUpper = '';
    let lastSigChar = '';
    let i = 0;

    while (i < src.length) {
      const ch = src[i];
      if (ch === '"' || ch === "'") {
        let j = i + 1;
        while (j < src.length) {
          if (src[j] === ch) {
            if (src[j + 1] === ch) j += 2;
            else {
              j++;
              break;
            }
          } else {
            j++;
          }
        }
        lastIdentUpper = '';
        lastSigChar = ch;
        i = j;
        continue;
      }
      if (ch === '[') {
        let depth = 1;
        let j = i + 1;
        while (j < src.length && depth > 0) {
          if (src[j] === "'" && j + 1 < src.length && "[]#'@".includes(src[j + 1])) {
            j += 2;
            continue;
          }
          if (src[j] === '[') depth++;
          else if (src[j] === ']') depth--;
          j++;
        }
        lastIdentUpper = '';
        lastSigChar = ']';
        i = j;
        continue;
      }
      if (/[A-Za-z_]/.test(ch)) {
        let j = i + 1;
        while (j < src.length && /[A-Za-z0-9_.]/.test(src[j])) j++;
        const identUpper = src.slice(i, j).toUpperCase();
        const prevCh = i > 0 ? src[i - 1] : '';
        let look = j;
        while (look < src.length && /\s/.test(src[look])) look++;
        const nextCh = src[look] ?? '';
        const isValidPrefix = prevCh !== '!' && prevCh !== '$' && prevCh !== '.';
        const isCallSite = nextCh === '(';
        const topCall = callStack.length > 0 ? callStack[callStack.length - 1] : null;
        const isEtaArg =
          !isCallSite &&
          topCall !== null &&
          ETA_HELPER_NAMES.has(topCall.name) &&
          topCall.argIndex >= 1 &&
          lastSigChar === ',' &&
          nextCh === ')';
        if (isValidPrefix && (isCallSite || isEtaArg)) {
          const id = idByUpper.get(identUpper);
          if (id && id !== excludeFnId) seen.add(id);
        }
        lastIdentUpper = identUpper;
        lastSigChar = 'A';
        i = j;
        continue;
      }
      if (ch === '(') {
        callStack.push({ name: lastIdentUpper, argIndex: 0 });
        lastIdentUpper = '';
        lastSigChar = '(';
      } else if (ch === ',') {
        if (callStack.length > 0) callStack[callStack.length - 1].argIndex++;
        lastIdentUpper = '';
        lastSigChar = ',';
      } else if (ch === ')') {
        if (callStack.length > 0) callStack.pop();
        lastIdentUpper = '';
        lastSigChar = ')';
      } else if (!/\s/.test(ch)) {
        lastIdentUpper = '';
        lastSigChar = ch;
      }
      i++;
    }

    for (const id of seen) {
      counts.set(id, (counts.get(id) ?? 0) + 1);
    }
  };

  for (const sheet of workbook.sheets) {
    for (const cell of Object.values(sheet.cells)) {
      if (cell.raw && cell.raw.startsWith('=')) recordFormula(cell.raw);
    }
    for (const t of sheet.tables ?? []) {
      if (!t.calculatedFields) continue;
      for (const cf of Object.values(t.calculatedFields)) {
        if (cf?.formula) recordFormula(cf.formula);
      }
    }
  }
  for (const nf of fns) {
    recordFormula(nf.body, nf.id);
  }
  return counts;
}

export function sanitizeNamedFunctions(raw: unknown): NamedFunction[] {
  if (!Array.isArray(raw)) return [];
  const seenIds = new Set<string>();
  const seenNames = new Set<string>();
  const result: NamedFunction[] = [];

  for (const item of raw) {
    if (!item || typeof item !== 'object') continue;
    const rec = item as Partial<NamedFunction>;
    const id = typeof rec.id === 'string' && rec.id.trim() ? rec.id.trim() : '';
    const name = typeof rec.name === 'string' ? rec.name.trim() : '';
    const body = typeof rec.body === 'string' ? normalizeFunctionBody(rec.body) : '';
    if (!id || !name || !body) continue;
    if (!IDENT_RE.test(name)) continue;
    const upper = name.toUpperCase();
    if (RESERVED_NAMES.has(upper) || CELL_REF_RE.test(name) || SPECIAL_BUILTINS.has(upper)) {
      continue;
    }
    if (seenIds.has(id) || seenNames.has(upper)) continue;

    const rawParams = Array.isArray(rec.params) ? rec.params : [];
    const cleanParams: NamedFunctionParam[] = [];
    const seenParams = new Set<string>();
    let validParams = true;
    let sawOptional = false;

    for (const rp of rawParams) {
      if (!rp || typeof rp !== 'object') {
        validParams = false;
        break;
      }
      const pRec = rp as Partial<NamedFunctionParam>;
      const pName = typeof pRec.name === 'string' ? pRec.name.trim() : '';
      if (!pName || !IDENT_RE.test(pName) || RESERVED_NAMES.has(pName.toUpperCase()) || CELL_REF_RE.test(pName)) {
        validParams = false;
        break;
      }
      const pUpper = pName.toUpperCase();
      if (seenParams.has(pUpper)) {
        validParams = false;
        break;
      }
      seenParams.add(pUpper);
      const isOptional = Boolean(pRec.optional);
      if (isOptional) {
        sawOptional = true;
      } else if (sawOptional) {
        // Normalize trailing required params to optional only if needed? Better reject malformed.
        validParams = false;
        break;
      }
      const desc =
        typeof pRec.description === 'string' && pRec.description.trim()
          ? pRec.description.trim().slice(0, 160)
          : undefined;
      cleanParams.push({
        name: pName,
        ...(isOptional ? { optional: true } : {}),
        ...(desc ? { description: desc } : {}),
      });
    }

    if (!validParams) continue;

    seenIds.add(id);
    seenNames.add(upper);

    const description =
      typeof rec.description === 'string' && rec.description.trim()
        ? rec.description.trim().slice(0, 240)
        : undefined;

    result.push({
      id,
      name,
      params: cleanParams,
      body,
      ...(description ? { description } : {}),
      ...(typeof rec.createdAt === 'string' ? { createdAt: rec.createdAt } : {}),
      ...(typeof rec.updatedAt === 'string' ? { updatedAt: rec.updatedAt } : {}),
    });
  }

  return result;
}
