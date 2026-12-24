import { escapeIdent, type SqliteTableInfo } from './sqliteClient';

export type SqlSuggestionKind = 'table' | 'column' | 'alias';

export interface SqlSuggestion {
  id: string;
  kind: SqlSuggestionKind;
  label: string;
  insertText: string;
  detail: string;
  badge?: string;
  replaceStart: number;
  replaceEnd: number;
  /** When true, keep the popup open and immediately re-query (e.g. after inserting "alias.") */
  keepOpen?: boolean;
}

export interface SqlAutocompleteResult {
  contextLabel: string;
  items: SqlSuggestion[];
}

export interface SqlTableRef {
  table: SqliteTableInfo;
  alias: string | null;
}

const RESERVED_AFTER_TABLE = new Set([
  'where',
  'join',
  'inner',
  'left',
  'right',
  'full',
  'cross',
  'natural',
  'outer',
  'on',
  'using',
  'group',
  'order',
  'having',
  'limit',
  'offset',
  'union',
  'intersect',
  'except',
  'set',
  'values',
  'select',
  'window',
  'from',
]);

const FIELD_CLAUSE_KEYWORDS = new Set(['select', 'where', 'on', 'group', 'order', 'having']);

const IDENT_START_RE = /^[A-Za-z_][A-Za-z0-9_]*$/;

function formatSqlIdentForInsert(name: string): string {
  if (IDENT_START_RE.test(name)) {
    return name;
  }
  return escapeIdent(name);
}

function unquoteIdent(raw: string): string {
  const t = raw.trim();
  if (t.length >= 2) {
    if (t.startsWith('"') && t.endsWith('"')) {
      return t.slice(1, -1).replace(/""/g, '"');
    }
    if (t.startsWith('`') && t.endsWith('`')) {
      return t.slice(1, -1).replace(/``/g, '`');
    }
    if (t.startsWith('[') && t.endsWith(']')) {
      return t.slice(1, -1);
    }
  }
  return t;
}

/**
 * Split SQL into statements respecting strings, quoted identifiers, and comments,
 * and return the statement containing `cursor`.
 */
export function getStatementAtCursor(
  sql: string,
  cursor: number,
): { text: string; startOffset: number; localCursor: number } {
  let stmtStart = 0;
  let i = 0;
  const n = sql.length;
  let inSingle = false;
  let inDouble = false;
  let inBacktick = false;
  let inBracket = false;
  let inLineComment = false;
  let inBlockComment = false;

  while (i < n) {
    const ch = sql[i];
    const next = i + 1 < n ? sql[i + 1] : '';

    if (inLineComment) {
      if (ch === '\n') inLineComment = false;
      i++;
      continue;
    }
    if (inBlockComment) {
      if (ch === '*' && next === '/') {
        inBlockComment = false;
        i += 2;
        continue;
      }
      i++;
      continue;
    }
    if (inSingle) {
      if (ch === "'" && next === "'") {
        i += 2;
        continue;
      }
      if (ch === "'") inSingle = false;
      i++;
      continue;
    }
    if (inDouble) {
      if (ch === '"' && next === '"') {
        i += 2;
        continue;
      }
      if (ch === '"') inDouble = false;
      i++;
      continue;
    }
    if (inBacktick) {
      if (ch === '`' && next === '`') {
        i += 2;
        continue;
      }
      if (ch === '`') inBacktick = false;
      i++;
      continue;
    }
    if (inBracket) {
      if (ch === ']') inBracket = false;
      i++;
      continue;
    }

    if (ch === '-' && next === '-') {
      inLineComment = true;
      i += 2;
      continue;
    }
    if (ch === '/' && next === '*') {
      inBlockComment = true;
      i += 2;
      continue;
    }
    if (ch === "'") {
      inSingle = true;
      i++;
      continue;
    }
    if (ch === '"') {
      inDouble = true;
      i++;
      continue;
    }
    if (ch === '`') {
      inBacktick = true;
      i++;
      continue;
    }
    if (ch === '[') {
      inBracket = true;
      i++;
      continue;
    }

    if (ch === ';') {
      if (cursor <= i) {
        return {
          text: sql.slice(stmtStart, i),
          startOffset: stmtStart,
          localCursor: Math.max(0, cursor - stmtStart),
        };
      }
      stmtStart = i + 1;
    }
    i++;
  }

  return {
    text: sql.slice(stmtStart),
    startOffset: stmtStart,
    localCursor: Math.max(0, cursor - stmtStart),
  };
}

/**
 * Strip comments and single-quoted string literals while keeping the exact character length
 * so token positions still match the original SQL text.
 */
function maskCommentsAndStrings(sql: string): string {
  const out = sql.split('');
  let i = 0;
  const n = sql.length;
  while (i < n) {
    const ch = sql[i];
    const next = i + 1 < n ? sql[i + 1] : '';
    if (ch === '-' && next === '-') {
      while (i < n && sql[i] !== '\n') {
        out[i] = ' ';
        i++;
      }
      continue;
    }
    if (ch === '/' && next === '*') {
      out[i] = ' ';
      out[i + 1] = ' ';
      i += 2;
      while (i < n) {
        if (sql[i] === '*' && i + 1 < n && sql[i + 1] === '/') {
          out[i] = ' ';
          out[i + 1] = ' ';
          i += 2;
          break;
        }
        if (out[i] !== '\n') out[i] = ' ';
        i++;
      }
      continue;
    }
    if (ch === "'") {
      out[i] = ' ';
      i++;
      while (i < n) {
        if (sql[i] === "'" && i + 1 < n && sql[i + 1] === "'") {
          out[i] = ' ';
          out[i + 1] = ' ';
          i += 2;
          continue;
        }
        if (sql[i] === "'") {
          out[i] = ' ';
          i++;
          break;
        }
        if (out[i] !== '\n') out[i] = ' ';
        i++;
      }
      continue;
    }
    i++;
  }
  return out.join('');
}

const TABLE_IDENT_PART = '(?:"(?:""|[^"])*"|`(?:``|[^`])*`|\\[[^\\]]*\\]|[A-Za-z_][A-Za-z0-9_$]*)';
const ALIAS_PART = `(?:\\s+(?:AS\\s+)?(${TABLE_IDENT_PART}))?`;
const FROM_OR_JOIN_RE = new RegExp(
  `\\b(FROM|JOIN)\\s+(${TABLE_IDENT_PART})${ALIAS_PART}`,
  'gi',
);

/**
 * Extract all tables & views (plus optional aliases) referenced in FROM and JOIN clauses
 * of the current SQL statement, including comma-separated tables after FROM.
 */
export function extractTableRefs(statement: string, tables: SqliteTableInfo[]): SqlTableRef[] {
  if (tables.length === 0) return [];
  const masked = maskCommentsAndStrings(statement);
  const byLowerName = new Map<string, SqliteTableInfo>();
  for (const t of tables) {
    byLowerName.set(t.name.toLowerCase(), t);
  }

  const refs: SqlTableRef[] = [];
  const seenKey = new Set<string>();

  const pushRef = (rawTable: string, rawAlias: string | undefined) => {
    const cleanTable = unquoteIdent(rawTable);
    const matched = byLowerName.get(cleanTable.toLowerCase());
    if (!matched) return;
    let alias: string | null = null;
    if (rawAlias) {
      const cleanAlias = unquoteIdent(rawAlias);
      if (cleanAlias && !RESERVED_AFTER_TABLE.has(cleanAlias.toLowerCase())) {
        alias = cleanAlias;
      }
    }
    const key = `${matched.name.toLowerCase()}|${(alias ?? '').toLowerCase()}`;
    if (seenKey.has(key)) return;
    seenKey.add(key);
    refs.push({ table: matched, alias });
  };

  let match: RegExpExecArray | null;
  FROM_OR_JOIN_RE.lastIndex = 0;
  while ((match = FROM_OR_JOIN_RE.exec(masked)) !== null) {
    const keyword = match[1].toUpperCase();
    const rawTable = match[2];
    const rawAlias = match[3];
    pushRef(rawTable, rawAlias);

    // Handle comma-separated tables in FROM clause: FROM orders o, customers c WHERE ...
    if (keyword === 'FROM') {
      // Only skip the alias token if it wasn't actually a reserved keyword
      let pos = match.index + match[0].length;
      if (rawAlias && RESERVED_AFTER_TABLE.has(unquoteIdent(rawAlias).toLowerCase())) {
        pos = match.index + match[0].length - rawAlias.length;
      }
      const commaTableRe = new RegExp(`^\\s*,\\s*(${TABLE_IDENT_PART})${ALIAS_PART}`, 'i');
      while (pos < masked.length) {
        const rest = masked.slice(pos);
        const cm = commaTableRe.exec(rest);
        if (!cm) break;
        pushRef(cm[1], cm[2]);
        let advance = cm[0].length;
        if (cm[2] && RESERVED_AFTER_TABLE.has(unquoteIdent(cm[2]).toLowerCase())) {
          advance -= cm[2].length;
        }
        pos += advance;
      }
    }
  }

  return refs;
}

/**
 * Determine the partial identifier (and optional opening quote) directly before `localCursor`.
 */
function getTrailingToken(
  maskedBeforeCursor: string,
): { prefix: string; rawStart: number; quoteChar: string | null } {
  // Check for open quoted identifier right before cursor: "ord  or `ord or [ord
  const quotedMatch = maskedBeforeCursor.match(/([`"\[]?)([A-Za-z0-9_$ ]*)$/);
  if (quotedMatch) {
    const q = quotedMatch[1];
    if (q === '"' || q === '`' || q === '[') {
      const start = maskedBeforeCursor.length - quotedMatch[0].length;
      return { prefix: quotedMatch[2], rawStart: start, quoteChar: q };
    }
  }

  const wordMatch = maskedBeforeCursor.match(/([A-Za-z_][A-Za-z0-9_$]*)$/);
  if (wordMatch) {
    return {
      prefix: wordMatch[1],
      rawStart: maskedBeforeCursor.length - wordMatch[1].length,
      quoteChar: null,
    };
  }

  return {
    prefix: '',
    rawStart: maskedBeforeCursor.length,
    quoteChar: null,
  };
}

/**
 * Rank candidates by prefix match first, then substring match, then original/alphabetical order.
 */
function matchesAndScore(candidate: string, query: string): number | null {
  if (!query) return 0;
  const c = candidate.toLowerCase();
  const q = query.toLowerCase();
  if (c === q) return 0;
  if (c.startsWith(q)) return 1;
  const idx = c.indexOf(q);
  if (idx > 0) return 2 + idx * 0.01;
  return null;
}

/**
 * Find the most recent SQL clause keyword strictly before `cursor` (e.g. 'select', 'from', 'join', 'where').
 */
function detectActiveClause(maskedBeforeCursor: string): string | null {
  const kwRe = /\b(select|from|join|where|on|group\s+by|order\s+by|having|limit|offset|set|values|into|update|delete|insert)\b/gi;
  let last: string | null = null;
  let m: RegExpExecArray | null;
  while ((m = kwRe.exec(maskedBeforeCursor)) !== null) {
    const raw = m[1].toLowerCase().replace(/\s+/g, ' ');
    if (raw === 'group by') last = 'group';
    else if (raw === 'order by') last = 'order';
    else last = raw;
  }
  return last;
}

function isCursorInStringOrComment(sql: string, cursor: number): boolean {
  let i = 0;
  const limit = Math.min(cursor, sql.length);
  let inSingle = false;
  let inLineComment = false;
  let inBlockComment = false;

  while (i < limit) {
    const ch = sql[i];
    const next = i + 1 < sql.length ? sql[i + 1] : '';

    if (inLineComment) {
      if (ch === '\n') inLineComment = false;
      i++;
      continue;
    }
    if (inBlockComment) {
      if (ch === '*' && next === '/') {
        inBlockComment = false;
        i += 2;
        continue;
      }
      i++;
      continue;
    }
    if (inSingle) {
      if (ch === "'" && next === "'") {
        i += 2;
        continue;
      }
      if (ch === "'") inSingle = false;
      i++;
      continue;
    }

    if (ch === '-' && next === '-') {
      inLineComment = true;
      i += 2;
      continue;
    }
    if (ch === '/' && next === '*') {
      inBlockComment = true;
      i += 2;
      continue;
    }
    if (ch === "'") {
      inSingle = true;
      i++;
      continue;
    }
    i++;
  }

  return inSingle || inLineComment || inBlockComment;
}

/**
 * Compute autocomplete suggestions at `cursor` inside `sql`.
 */
export function getSqlAutocomplete(
  sql: string,
  cursor: number,
  tables: SqliteTableInfo[],
): SqlAutocompleteResult | null {
  if (tables.length === 0) return null;

  const { text: stmt, startOffset, localCursor } = getStatementAtCursor(sql, cursor);
  if (isCursorInStringOrComment(stmt, localCursor)) {
    return null;
  }

  const maskedStmt = maskCommentsAndStrings(stmt);
  const maskedBefore = maskedStmt.slice(0, localCursor);

  // ------------------------------------------------------------------
  // 1) FROM / JOIN -> suggest table & view names
  // ------------------------------------------------------------------
  const fromJoinCtxRe = /\b(FROM|JOIN)\s+("[^"]*|'[^']*|`[^`]*|\[[^\]]*|[A-Za-z0-9_$]*)$/i;
  const fromJoinMatch = fromJoinCtxRe.exec(maskedBefore);
  if (fromJoinMatch) {
    const kw = fromJoinMatch[1].toUpperCase();
    const rawTyped = fromJoinMatch[2];
    const quoteChar =
      rawTyped.startsWith('"') || rawTyped.startsWith('`') || rawTyped.startsWith('[')
        ? rawTyped[0]
        : null;
    const prefix = quoteChar ? rawTyped.slice(1) : rawTyped;
    const replaceStart = startOffset + localCursor - rawTyped.length;
    const replaceEnd = cursor;

    const scored: Array<{ score: number; item: SqlSuggestion }> = [];
    for (const t of tables) {
      const score = matchesAndScore(t.name, prefix);
      if (score === null) continue;
      const insertText = formatSqlIdentForInsert(t.name);
      const countNote =
        t.rowCount !== null ? `${t.rowCount.toLocaleString()} rows` : `${t.columns.length} cols`;
      scored.push({
        score,
        item: {
          id: `table:${t.name}`,
          kind: 'table',
          label: t.name,
          insertText,
          detail: `${t.type} · ${countNote}`,
          badge: t.type === 'view' ? 'VIEW' : undefined,
          replaceStart,
          replaceEnd,
        },
      });
    }

    scored.sort((a, b) => a.score - b.score || a.item.label.localeCompare(b.item.label));
    if (scored.length === 0) return null;
    return {
      contextLabel: `Tables (${kw})`,
      items: scored.slice(0, 30).map((s) => s.item),
    };
  }

  // Also handle comma-separated table slot right after FROM: e.g. `FROM orders o, `
  const activeClause = detectActiveClause(maskedBefore);
  const tableRefs = extractTableRefs(stmt, tables);

  if (activeClause === 'from' && /,\s*([`"\[]?[A-Za-z0-9_$]*)$/.test(maskedBefore)) {
    const commaMatch = /,\s*([`"\[]?[A-Za-z0-9_$]*)$/.exec(maskedBefore);
    if (commaMatch) {
      const rawTyped = commaMatch[1];
      const prefix =
        rawTyped.startsWith('"') || rawTyped.startsWith('`') || rawTyped.startsWith('[')
          ? rawTyped.slice(1)
          : rawTyped;
      const replaceStart = startOffset + localCursor - rawTyped.length;
      const scored: Array<{ score: number; item: SqlSuggestion }> = [];
      for (const t of tables) {
        const score = matchesAndScore(t.name, prefix);
        if (score === null) continue;
        scored.push({
          score,
          item: {
            id: `table-comma:${t.name}`,
            kind: 'table',
            label: t.name,
            insertText: formatSqlIdentForInsert(t.name),
            detail: `${t.type} · ${t.columns.length} cols`,
            badge: t.type === 'view' ? 'VIEW' : undefined,
            replaceStart,
            replaceEnd: cursor,
          },
        });
      }
      scored.sort((a, b) => a.score - b.score || a.item.label.localeCompare(b.item.label));
      if (scored.length > 0) {
        return {
          contextLabel: 'Tables (FROM)',
          items: scored.slice(0, 30).map((s) => s.item),
        };
      }
    }
  }

  // ------------------------------------------------------------------
  // 2) Qualified aliasOrTable.col -> refine fields strictly to that table!
  // ------------------------------------------------------------------
  const qualRe = new RegExp(`(${TABLE_IDENT_PART})\\.([\`"\\[]?[A-Za-z0-9_$]*)$`);
  const qualMatch = qualRe.exec(maskedBefore);
  if (qualMatch) {
    const rawQualifier = unquoteIdent(qualMatch[1]);
    const qualLower = rawQualifier.toLowerCase();
    const rawPartial = qualMatch[2];
    const hasOpenQuote =
      rawPartial.startsWith('"') || rawPartial.startsWith('`') || rawPartial.startsWith('[');
    const partialCol = hasOpenQuote ? rawPartial.slice(1) : rawPartial;
    const replaceStart = startOffset + localCursor - rawPartial.length;

    // Match alias first, then table name among FROM/JOIN refs, then any table in DB
    const matchedRef =
      tableRefs.find((r) => r.alias?.toLowerCase() === qualLower) ??
      tableRefs.find((r) => r.table.name.toLowerCase() === qualLower);
    const targetTable =
      matchedRef?.table ?? tables.find((t) => t.name.toLowerCase() === qualLower);

    if (!targetTable) return null;

    const scored: Array<{ score: number; item: SqlSuggestion }> = [];
    for (const col of targetTable.columns) {
      const score = matchesAndScore(col.name, partialCol);
      if (score === null) continue;
      scored.push({
        score,
        item: {
          id: `qcol:${targetTable.name}:${col.name}`,
          kind: 'column',
          label: col.name,
          insertText: formatSqlIdentForInsert(col.name),
          detail: `${col.type}${col.pk ? ' · PK' : ''}`,
          badge: matchedRef?.alias ?? targetTable.name,
          replaceStart,
          replaceEnd: cursor,
        },
      });
    }

    scored.sort((a, b) => a.score - b.score || a.item.label.localeCompare(b.item.label));
    if (scored.length === 0) return null;
    const labelSuffix =
      matchedRef?.alias && matchedRef.alias.toLowerCase() !== targetTable.name.toLowerCase()
        ? `${matchedRef.alias} → ${targetTable.name}`
        : targetTable.name;
    return {
      contextLabel: `Fields (${labelSuffix})`,
      items: scored.slice(0, 40).map((s) => s.item),
    };
  }

  // ------------------------------------------------------------------
  // 3) Unqualified field suggestions in SELECT / WHERE / ON / GROUP BY / ORDER BY / HAVING
  // ------------------------------------------------------------------
  if (!activeClause || !FIELD_CLAUSE_KEYWORDS.has(activeClause)) {
    return null;
  }
  if (tableRefs.length === 0) {
    return null;
  }

  // Only suggest when cursor is right after whitespace, comma, open paren, operator, or typing an identifier
  const { prefix, rawStart } = getTrailingToken(maskedBefore);
  const charBeforeToken = rawStart > 0 ? maskedBefore[rawStart - 1] : '';
  const validBoundary =
    rawStart === 0 || /[\s,(=<>!+\-*/%]/.test(charBeforeToken);
  if (!validBoundary) {
    return null;
  }

  // Skip when the user is literally typing the clause keyword itself (e.g. "SEL")
  if (prefix && FIELD_CLAUSE_KEYWORDS.has(prefix.toLowerCase()) && rawStart === 0) {
    return null;
  }

  const replaceStart = startOffset + rawStart;
  const replaceEnd = cursor;
  const multiTable = tableRefs.length > 1;

  // Count column name collisions across referenced tables so ambiguous columns get auto-qualified
  const colCounts = new Map<string, number>();
  for (const ref of tableRefs) {
    for (const col of ref.table.columns) {
      const k = col.name.toLowerCase();
      colCounts.set(k, (colCounts.get(k) ?? 0) + 1);
    }
  }

  const aliasItems: Array<{ score: number; item: SqlSuggestion }> = [];
  const columnItems: Array<{ score: number; item: SqlSuggestion }> = [];
  const seenAliases = new Set<string>();

  for (const ref of tableRefs) {
    const qualifier = ref.alias ?? ref.table.name;
    const qualLower = qualifier.toLowerCase();
    if ((ref.alias || multiTable) && !seenAliases.has(qualLower)) {
      seenAliases.add(qualLower);
      const aliasScore = matchesAndScore(qualifier, prefix);
      if (aliasScore !== null) {
        aliasItems.push({
          score: aliasScore - (ref.alias ? 0.25 : 0.1),
          item: {
            id: `alias:${qualifier}`,
            kind: 'alias',
            label: `${qualifier}.`,
            insertText: `${formatSqlIdentForInsert(qualifier)}.`,
            detail: ref.alias
              ? `${ref.table.name} (${ref.table.columns.length} fields)`
              : `${ref.table.columns.length} fields`,
            badge: 'ALIAS',
            replaceStart,
            replaceEnd,
            keepOpen: true,
          },
        });
      }
    }

    for (const col of ref.table.columns) {
      const colScore = matchesAndScore(col.name, prefix);
      if (colScore === null) continue;
      const isAmbiguous = (colCounts.get(col.name.toLowerCase()) ?? 0) > 1;
      const safeCol = formatSqlIdentForInsert(col.name);
      const insertText = isAmbiguous
        ? `${formatSqlIdentForInsert(qualifier)}.${safeCol}`
        : safeCol;
      columnItems.push({
        score: colScore,
        item: {
          id: `col:${qualifier}:${col.name}`,
          kind: 'column',
          label: col.name,
          insertText,
          detail: `${col.type}${col.pk ? ' · PK' : ''}`,
          badge: multiTable || ref.alias ? qualifier : undefined,
          replaceStart,
          replaceEnd,
        },
      });
    }
  }

  aliasItems.sort((a, b) => a.score - b.score || a.item.label.localeCompare(b.item.label));
  columnItems.sort((a, b) => a.score - b.score || a.item.label.localeCompare(b.item.label));

  const combined = [...aliasItems, ...columnItems];

  if (combined.length === 0) return null;

  const clauseUpper = activeClause.toUpperCase();
  const tableSummary =
    tableRefs.length === 1
      ? tableRefs[0].alias
        ? `${tableRefs[0].table.name} AS ${tableRefs[0].alias}`
        : tableRefs[0].table.name
      : `${tableRefs.length} tables`;

  return {
    contextLabel: `Fields (${clauseUpper} · ${tableSummary})`,
    items: combined.slice(0, 40).map((s) => s.item),
  };
}
