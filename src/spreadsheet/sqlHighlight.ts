/**
 * Offline SQLite syntax highlighter tokenizer, formatter, statement splitter,
 * and reusable query snippets for the FolioSheets SQL IDE.
 */

export type SqlTokenType =
  | 'keyword'
  | 'function'
  | 'string'
  | 'identifier'
  | 'number'
  | 'comment'
  | 'param'
  | 'operator'
  | 'punctuation'
  | 'text';

export interface SqlToken {
  type: SqlTokenType;
  value: string;
}

export const SQLITE_KEYWORDS = new Set([
  'ABORT', 'ACTION', 'ADD', 'AFTER', 'ALL', 'ALTER', 'ALWAYS', 'ANALYZE', 'AND', 'AS', 'ASC',
  'ATTACH', 'AUTOINCREMENT', 'BEFORE', 'BEGIN', 'BETWEEN', 'BY', 'CASCADE', 'CASE', 'CAST',
  'CHECK', 'COLLATE', 'COLUMN', 'COMMIT', 'CONFLICT', 'CONSTRAINT', 'CREATE', 'CROSS',
  'CURRENT', 'CURRENT_DATE', 'CURRENT_TIME', 'CURRENT_TIMESTAMP', 'DATABASE', 'DEFAULT',
  'DEFERRABLE', 'DEFERRED', 'DELETE', 'DESC', 'DETACH', 'DISTINCT', 'DO', 'DROP', 'EACH',
  'ELSE', 'END', 'ESCAPE', 'EXCEPT', 'EXCLUDE', 'EXCLUSIVE', 'EXISTS', 'EXPLAIN', 'FAIL',
  'FALSE', 'FILTER', 'FIRST', 'FOLLOWING', 'FOR', 'FOREIGN', 'FROM', 'FULL', 'GENERATED',
  'GLOB', 'GROUP', 'GROUPS', 'HAVING', 'IF', 'IGNORE', 'IMMEDIATE', 'IN', 'INDEX', 'INDEXED',
  'INITIALLY', 'INNER', 'INSERT', 'INSTEAD', 'INTERSECT', 'INTO', 'IS', 'ISNULL', 'JOIN',
  'KEY', 'LAST', 'LEFT', 'LIKE', 'LIMIT', 'MATCH', 'MATERIALIZED', 'NATURAL', 'NO', 'NOT',
  'NOTHING', 'NOTNULL', 'NULL', 'NULLS', 'OF', 'OFFSET', 'ON', 'OR', 'ORDER', 'OTHERS',
  'OUTER', 'OVER', 'PARTITION', 'PLAN', 'PRAGMA', 'PRECEDING', 'PRIMARY', 'QUERY', 'RAISE',
  'RANGE', 'RECURSIVE', 'REFERENCES', 'REGEXP', 'REINDEX', 'RELEASE', 'RENAME', 'REPLACE',
  'RESTRICT', 'RETURNING', 'RIGHT', 'ROLLBACK', 'ROW', 'ROWS', 'SAVEPOINT', 'SELECT', 'SET',
  'STORED', 'STRICT', 'TABLE', 'TEMP', 'TEMPORARY', 'THEN', 'TIES', 'TO', 'TRANSACTION',
  'TRIGGER', 'TRUE', 'UNBOUNDED', 'UNION', 'UNIQUE', 'UPDATE', 'USING', 'VACUUM', 'VALUES',
  'VIEW', 'VIRTUAL', 'WHEN', 'WHERE', 'WINDOW', 'WITH', 'WITHOUT',
  // Common SQLite column affinity / storage type keywords
  'INT', 'INTEGER', 'REAL', 'FLOAT', 'DOUBLE', 'TEXT', 'VARCHAR', 'CHAR', 'CLOB', 'BLOB',
  'NUMERIC', 'DECIMAL', 'BOOLEAN', 'DATE', 'DATETIME',
]);

export const SQLITE_FUNCTIONS = new Set([
  // Aggregate
  'AVG', 'COUNT', 'GROUP_CONCAT', 'MAX', 'MIN', 'STRING_AGG', 'SUM', 'TOTAL',
  // Core scalar
  'ABS', 'CHANGES', 'CHAR', 'COALESCE', 'CONCAT', 'CONCAT_WS', 'FORMAT', 'HEX', 'IFNULL',
  'IIF', 'INSTR', 'LAST_INSERT_ROWID', 'LENGTH', 'LIKELIHOOD', 'LIKELY', 'LOAD_EXTENSION',
  'LOWER', 'LTRIM', 'NULLIF', 'OCTET_LENGTH', 'PRINTF', 'QUOTE', 'RANDOM', 'RANDOMBLOB',
  'ROUND', 'RTRIM', 'SIGN', 'SOUNDEX', 'SQLITE_COMPILEOPTION_GET', 'SQLITE_SOURCE_ID',
  'SQLITE_VERSION', 'SUBSTR', 'SUBSTRING', 'TOTAL_CHANGES', 'TRIM', 'TYPEOF', 'UNHEX',
  'UNICODE', 'UNLIKELY', 'UPPER', 'ZEROBLOB',
  // Date / Time
  'JULIANDAY', 'STRFTIME', 'TIMEDIFF', 'UNIXEPOCH',
  // Math
  'ACOS', 'ACOSH', 'ASIN', 'ASINH', 'ATAN', 'ATAN2', 'ATANH', 'CEIL', 'CEILING', 'COS',
  'COSH', 'DEGREES', 'EXP', 'FLOOR', 'LN', 'LOG', 'LOG10', 'LOG2', 'MOD', 'PI', 'POW',
  'POWER', 'RADIANS', 'SIN', 'SINH', 'SQRT', 'TAN', 'TANH', 'TRUNC',
  // Window
  'CUME_DIST', 'DENSE_RANK', 'FIRST_VALUE', 'LAG', 'LAST_VALUE', 'LEAD', 'NTH_VALUE',
  'NTILE', 'PERCENT_RANK', 'RANK', 'ROW_NUMBER',
  // JSON
  'JSON', 'JSON_ARRAY', 'JSON_ARRAY_LENGTH', 'JSON_ERROR_POSITION', 'JSON_EXTRACT',
  'JSON_GROUP_ARRAY', 'JSON_GROUP_OBJECT', 'JSON_INSERT', 'JSON_OBJECT', 'JSON_PATCH',
  'JSON_PRETTY', 'JSON_QUOTE', 'JSON_REMOVE', 'JSON_REPLACE', 'JSON_SET', 'JSON_TYPE',
  'JSON_VALID', 'JSON_EACH', 'JSON_TREE',
]);

/**
 * Tokenize SQLite SQL text into typed spans for syntax highlighting.
 * Concatenating all token values reproduces the exact input string verbatim.
 */
export function tokenizeSql(code: string): SqlToken[] {
  const tokens: SqlToken[] = [];
  const n = code.length;
  let i = 0;

  while (i < n) {
    const ch = code[i];
    const next = i + 1 < n ? code[i + 1] : '';

    // Line comment: -- ...
    if (ch === '-' && next === '-') {
      let end = i + 2;
      while (end < n && code[end] !== '\n') end++;
      tokens.push({ type: 'comment', value: code.slice(i, end) });
      i = end;
      continue;
    }

    // Block comment: /* ... */
    if (ch === '/' && next === '*') {
      let end = i + 2;
      while (end < n && !(code[end] === '*' && code[end + 1] === '/')) end++;
      if (end < n) end += 2;
      tokens.push({ type: 'comment', value: code.slice(i, end) });
      i = end;
      continue;
    }

    // Single-quoted string literal ('...' with '' escaping)
    if (ch === "'") {
      let end = i + 1;
      while (end < n) {
        if (code[end] === "'") {
          if (code[end + 1] === "'") {
            end += 2;
            continue;
          }
          end++;
          break;
        }
        end++;
      }
      tokens.push({ type: 'string', value: code.slice(i, end) });
      i = end;
      continue;
    }

    // Quoted identifiers: "...", `...`, [...]
    if (ch === '"' || ch === '`' || ch === '[') {
      const closeChar = ch === '[' ? ']' : ch;
      let end = i + 1;
      while (end < n) {
        if (code[end] === closeChar) {
          if (closeChar !== ']' && code[end + 1] === closeChar) {
            end += 2;
            continue;
          }
          end++;
          break;
        }
        end++;
      }
      tokens.push({ type: 'identifier', value: code.slice(i, end) });
      i = end;
      continue;
    }

    // Bind parameters: ?, :name, @name, $name
    if (ch === '?') {
      let end = i + 1;
      while (end < n && /[0-9]/.test(code[end])) end++;
      tokens.push({ type: 'param', value: code.slice(i, end) });
      i = end;
      continue;
    }
    if ((ch === ':' || ch === '@' || ch === '$') && /[A-Za-z_]/.test(next)) {
      let end = i + 2;
      while (end < n && /[A-Za-z0-9_]/.test(code[end])) end++;
      tokens.push({ type: 'param', value: code.slice(i, end) });
      i = end;
      continue;
    }

    // Numeric literal (hex, integer, decimal, scientific)
    if (
      /[0-9]/.test(ch) ||
      (ch === '.' && /[0-9]/.test(next))
    ) {
      let end = i;
      if (ch === '0' && (next === 'x' || next === 'X')) {
        end += 2;
        while (end < n && /[0-9a-fA-F]/.test(code[end])) end++;
      } else {
        while (end < n && /[0-9]/.test(code[end])) end++;
        if (end < n && code[end] === '.') {
          end++;
          while (end < n && /[0-9]/.test(code[end])) end++;
        }
        if (end < n && (code[end] === 'e' || code[end] === 'E')) {
          let expEnd = end + 1;
          if (expEnd < n && (code[expEnd] === '+' || code[expEnd] === '-')) expEnd++;
          if (expEnd < n && /[0-9]/.test(code[expEnd])) {
            end = expEnd;
            while (end < n && /[0-9]/.test(code[end])) end++;
          }
        }
      }
      tokens.push({ type: 'number', value: code.slice(i, end) });
      i = end;
      continue;
    }

    // Word (keyword, function, or identifier)
    if (/[A-Za-z_]/.test(ch)) {
      let end = i + 1;
      while (end < n && /[A-Za-z0-9_]/.test(code[end])) end++;
      const word = code.slice(i, end);
      const upper = word.toUpperCase();
      // Look ahead for '(' (skipping spaces) to detect function calls
      let look = end;
      while (look < n && (code[look] === ' ' || code[look] === '\t')) look++;
      const followedByParen = look < n && code[look] === '(';
      if (followedByParen && SQLITE_FUNCTIONS.has(upper)) {
        tokens.push({ type: 'function', value: word });
      } else if (SQLITE_KEYWORDS.has(upper)) {
        tokens.push({ type: 'keyword', value: word });
      } else if (SQLITE_FUNCTIONS.has(upper) && !followedByParen && upper === 'CURRENT_DATE') {
        tokens.push({ type: 'keyword', value: word });
      } else {
        tokens.push({ type: 'text', value: word });
      }
      i = end;
      continue;
    }

    // Multi-char operators
    const two = code.slice(i, i + 2);
    if (
      two === '!=' ||
      two === '<>' ||
      two === '<=' ||
      two === '>=' ||
      two === '||' ||
      two === '==' ||
      two === '<<' ||
      two === '>>' ||
      two === '->'
    ) {
      if (two === '->' && code[i + 2] === '>') {
        tokens.push({ type: 'operator', value: '->>' });
        i += 3;
      } else {
        tokens.push({ type: 'operator', value: two });
        i += 2;
      }
      continue;
    }

    if ('+-*/%=<>!&|~'.includes(ch)) {
      tokens.push({ type: 'operator', value: ch });
      i++;
      continue;
    }

    if ('(),.;'.includes(ch)) {
      tokens.push({ type: 'punctuation', value: ch });
      i++;
      continue;
    }

    // Whitespace or any other character
    let end = i + 1;
    while (end < n && /\s/.test(code[end]) && /\s/.test(ch)) end++;
    tokens.push({ type: 'text', value: code.slice(i, end) });
    i = end;
  }

  return tokens;
}

export interface SplitSqlStatement {
  text: string;
  startOffset: number;
  endOffset: number;
  startLine: number; // 1-based
}

/**
 * Split a SQLite script into executable statements, respecting strings,
 * quoted identifiers, comments, and BEGIN ... END blocks (triggers).
 */
export function splitSqlStatements(sql: string): SplitSqlStatement[] {
  const out: SplitSqlStatement[] = [];
  const n = sql.length;
  let i = 0;
  let line = 1;
  let stmtStart = 0;
  let stmtStartLine = 1;
  let stmtHasCode = false;
  let inSingle = false;
  let inDouble = false;
  let inBacktick = false;
  let inBracket = false;
  let inLineComment = false;
  let inBlockComment = false;
  let beginDepth = 0;

  const pushStatement = (endOffset: number) => {
    const raw = sql.slice(stmtStart, endOffset);
    const trimmed = raw.trim();
    if (trimmed && stmtHasCode) {
      const leadLen = raw.indexOf(trimmed);
      const preText = raw.slice(0, Math.max(0, leadLen));
      const extraLines = (preText.match(/\n/g) ?? []).length;
      out.push({
        text: trimmed,
        startOffset: stmtStart + Math.max(0, leadLen),
        endOffset: stmtStart + Math.max(0, leadLen) + trimmed.length,
        startLine: stmtStartLine + extraLines,
      });
    }
    stmtStart = endOffset + 1;
    stmtStartLine = line;
    stmtHasCode = false;
  };

  while (i < n) {
    const ch = sql[i];
    const next = i + 1 < n ? sql[i + 1] : '';

    if (ch === '\n') line++;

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
      if (ch === "'") {
        if (next === "'") {
          i += 2;
          continue;
        }
        inSingle = false;
      }
      i++;
      continue;
    }
    if (inDouble) {
      if (ch === '"') {
        if (next === '"') {
          i += 2;
          continue;
        }
        inDouble = false;
      }
      i++;
      continue;
    }
    if (inBacktick) {
      if (ch === '`') {
        if (next === '`') {
          i += 2;
          continue;
        }
        inBacktick = false;
      }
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
      stmtHasCode = true;
      i++;
      continue;
    }
    if (ch === '"') {
      inDouble = true;
      stmtHasCode = true;
      i++;
      continue;
    }
    if (ch === '`') {
      inBacktick = true;
      stmtHasCode = true;
      i++;
      continue;
    }
    if (ch === '[') {
      inBracket = true;
      stmtHasCode = true;
      i++;
      continue;
    }

    if (/[A-Za-z_]/.test(ch)) {
      let end = i + 1;
      while (end < n && /[A-Za-z0-9_]/.test(sql[end])) end++;
      const upper = sql.slice(i, end).toUpperCase();
      stmtHasCode = true;
      if (upper === 'BEGIN') {
        beginDepth += 1;
      } else if (upper === 'END' && beginDepth > 0) {
        beginDepth -= 1;
      }
      i = end;
      continue;
    }

    if (ch === ';' && beginDepth === 0) {
      pushStatement(i);
      i++;
      continue;
    }

    if (!/\s/.test(ch)) {
      stmtHasCode = true;
    }
    i++;
  }

  pushStatement(n);
  return out;
}

const MAJOR_CLAUSES = new Set([
  'SELECT',
  'FROM',
  'WHERE',
  'GROUP BY',
  'HAVING',
  'ORDER BY',
  'LIMIT',
  'OFFSET',
  'UNION',
  'UNION ALL',
  'INTERSECT',
  'EXCEPT',
  'VALUES',
  'SET',
  'JOIN',
  'INNER JOIN',
  'LEFT JOIN',
  'LEFT OUTER JOIN',
  'RIGHT JOIN',
  'RIGHT OUTER JOIN',
  'FULL JOIN',
  'FULL OUTER JOIN',
  'CROSS JOIN',
  'NATURAL JOIN',
  'WINDOW',
  'RETURNING',
]);

/**
 * Clean, offline SQLite formatter: uppercases keywords/functions, places major
 * clauses on their own lines, indents SELECT expressions and AND/OR predicates,
 * and preserves comments, strings, and quoted identifiers verbatim.
 */
export function formatSql(sql: string): string {
  const rawTokens = tokenizeSql(sql);
  // Collapse whitespace tokens while preserving line comments with trailing newline
  const parts: Array<{ type: SqlTokenType | 'ws'; value: string }> = [];
  for (const tok of rawTokens) {
    if (tok.type === 'text' && /^\s+$/.test(tok.value)) {
      if (parts.length > 0 && parts[parts.length - 1].type !== 'ws') {
        parts.push({ type: 'ws', value: ' ' });
      }
      continue;
    }
    if (tok.type === 'keyword' || tok.type === 'function') {
      parts.push({ type: tok.type, value: tok.value.toUpperCase() });
    } else {
      parts.push(tok);
    }
  }
  while (parts.length > 0 && parts[0].type === 'ws') parts.shift();
  while (parts.length > 0 && parts[parts.length - 1].type === 'ws') parts.pop();

  if (parts.length === 0) return '';

  const nonWs: SqlToken[] = parts.filter((p): p is SqlToken => p.type !== 'ws');
  const out: string[] = [];
  let parenDepth = 0;
  let inSelectList = false;
  let indentLevel = 0;
  let atLineStart = true;

  const appendNewline = (extraIndent = 0) => {
    while (out.length > 0 && (out[out.length - 1] === ' ')) out.pop();
    if (out.length > 0 && !out[out.length - 1].endsWith('\n')) {
      out.push('\n');
    }
    const total = Math.max(0, indentLevel + extraIndent);
    if (total > 0) out.push('  '.repeat(total));
    atLineStart = true;
  };

  const appendSpaceIfNeeded = () => {
    if (atLineStart || out.length === 0) return;
    const prev = out[out.length - 1];
    if (prev.endsWith(' ') || prev.endsWith('\n') || prev.endsWith('(') || prev.endsWith('.')) {
      return;
    }
    out.push(' ');
  };

  for (let i = 0; i < nonWs.length; i++) {
    const tok = nonWs[i];
    const next = nonWs[i + 1];
    const next2 = nonWs[i + 2];

    if (tok.type === 'comment') {
      if (tok.value.startsWith('--')) {
        if (!atLineStart) appendSpaceIfNeeded();
        out.push(tok.value);
        appendNewline(inSelectList && parenDepth === 0 ? 1 : 0);
      } else {
        appendSpaceIfNeeded();
        out.push(tok.value);
        atLineStart = false;
      }
      continue;
    }

    // Check 3-word and 2-word clause sequences at top level
    if (tok.type === 'keyword' && parenDepth === 0) {
      const upper1 = tok.value.toUpperCase();
      const upper2 = next?.type === 'keyword' ? `${upper1} ${next.value.toUpperCase()}` : '';
      const upper3 =
        next?.type === 'keyword' && next2?.type === 'keyword'
          ? `${upper2} ${next2.value.toUpperCase()}`
          : '';

      if (upper3 && MAJOR_CLAUSES.has(upper3)) {
        if (out.length > 0) appendNewline();
        out.push(upper3);
        inSelectList = false;
        atLineStart = false;
        i += 2;
        continue;
      }
      if (upper2 && MAJOR_CLAUSES.has(upper2)) {
        if (out.length > 0) appendNewline();
        out.push(upper2);
        inSelectList = false;
        atLineStart = false;
        i += 1;
        continue;
      }
      if (MAJOR_CLAUSES.has(upper1)) {
        if (out.length > 0) {
          if (upper1 === 'SELECT' && nonWs[i - 1]?.value === ';') {
            appendNewline();
            out.push('\n');
            atLineStart = true;
          } else {
            appendNewline();
          }
        }
        out.push(upper1);
        atLineStart = false;
        if (upper1 === 'SELECT') {
          inSelectList = true;
        } else {
          inSelectList = false;
        }
        continue;
      }
      if (upper1 === 'AND' || upper1 === 'OR') {
        appendNewline(1);
        out.push(upper1);
        atLineStart = false;
        continue;
      }
      if (upper1 === 'ON' && nonWs[i - 1]?.type !== 'keyword') {
        appendSpaceIfNeeded();
        out.push(upper1);
        atLineStart = false;
        continue;
      }
      if (upper1 === 'WITH') {
        if (out.length > 0) appendNewline();
        out.push(upper1);
        inSelectList = false;
        atLineStart = false;
        continue;
      }
      if (upper1 === 'DISTINCT' && inSelectList) {
        appendSpaceIfNeeded();
        out.push(upper1);
        atLineStart = false;
        continue;
      }
    }

    if (tok.value === ';') {
      while (out.length > 0 && out[out.length - 1] === ' ') out.pop();
      out.push(';');
      inSelectList = false;
      parenDepth = 0;
      indentLevel = 0;
      if (i < nonWs.length - 1) {
        out.push('\n\n');
        atLineStart = true;
      }
      continue;
    }

    if (tok.value === ',') {
      while (out.length > 0 && out[out.length - 1] === ' ') out.pop();
      out.push(',');
      atLineStart = false;
      if (inSelectList && parenDepth === 0) {
        appendNewline(1);
      } else {
        out.push(' ');
      }
      continue;
    }

    if (tok.value === '(') {
      // Functions keep '(' tightly attached; keywords/operators get a space
      const prev = nonWs[i - 1];
      if (prev?.type !== 'function' && prev?.type !== 'text') {
        appendSpaceIfNeeded();
      } else if (prev?.type === 'text' && prev.value.toUpperCase() === 'AS') {
        appendSpaceIfNeeded();
      }
      out.push('(');
      parenDepth += 1;
      atLineStart = false;
      continue;
    }

    if (tok.value === ')') {
      while (out.length > 0 && out[out.length - 1] === ' ') out.pop();
      out.push(')');
      parenDepth = Math.max(0, parenDepth - 1);
      atLineStart = false;
      continue;
    }

    if (tok.value === '.') {
      while (out.length > 0 && out[out.length - 1] === ' ') out.pop();
      out.push('.');
      atLineStart = false;
      continue;
    }

    if (inSelectList && parenDepth === 0 && nonWs[i - 1]?.value.toUpperCase() === 'SELECT') {
      if (tok.type === 'keyword' && tok.value === 'DISTINCT') {
        appendSpaceIfNeeded();
      } else {
        appendNewline(1);
      }
    } else if (
      inSelectList &&
      parenDepth === 0 &&
      nonWs[i - 1]?.type === 'keyword' &&
      nonWs[i - 1]?.value.toUpperCase() === 'DISTINCT'
    ) {
      appendNewline(1);
    } else {
      appendSpaceIfNeeded();
    }

    out.push(tok.value);
    atLineStart = false;
  }

  return out
    .join('')
    .split('\n')
    .map((line) => line.replace(/[ \t]+$/g, ''))
    .join('\n')
    .trim();
}

export interface SqlSnippet {
  id: string;
  title: string;
  category: string;
  description: string;
  code: string;
}

export const SQL_SNIPPETS: SqlSnippet[] = [
  {
    id: 'select-basic',
    title: 'Select & Filter',
    category: 'Basics',
    description: 'Select columns with WHERE filtering and sorting',
    code: `SELECT
  col1,
  col2
FROM table_name
WHERE col1 IS NOT NULL
ORDER BY col1 ASC
LIMIT 100;`,
  },
  {
    id: 'left-join',
    title: 'LEFT JOIN with Aliases',
    category: 'Joins',
    description: 'Join two tables cleanly using unique AS aliases',
    code: `SELECT
  a.id AS primary_id,
  a.name AS primary_name,
  b.name AS related_name,
  b.amount
FROM table_a a
LEFT JOIN table_b b
  ON a.id = b.table_a_id
ORDER BY a.id;`,
  },
  {
    id: 'group-agg',
    title: 'Group By & Aggregates',
    category: 'Aggregation',
    description: 'Summarize rows with COUNT, SUM, AVG, and HAVING',
    code: `SELECT
  category,
  COUNT(*) AS row_count,
  ROUND(SUM(amount), 2) AS total_amount,
  ROUND(AVG(amount), 2) AS avg_amount
FROM table_name
GROUP BY category
HAVING COUNT(*) >= 1
ORDER BY total_amount DESC;`,
  },
  {
    id: 'cte',
    title: 'CTE (WITH Query)',
    category: 'Advanced',
    description: 'Break complex queries into readable named steps',
    code: `WITH filtered AS (
  SELECT *
  FROM table_name
  WHERE status = 'active'
),
summary AS (
  SELECT
    category,
    COUNT(*) AS total
  FROM filtered
  GROUP BY category
)
SELECT *
FROM summary
ORDER BY total DESC;`,
  },
  {
    id: 'window-rank',
    title: 'Window Function (Rank)',
    category: 'Advanced',
    description: 'Rank rows inside each group with ROW_NUMBER and running total',
    code: `SELECT
  category,
  name,
  amount,
  ROW_NUMBER() OVER (
    PARTITION BY category
    ORDER BY amount DESC
  ) AS rank_in_group,
  SUM(amount) OVER (
    PARTITION BY category
    ORDER BY date_col
  ) AS running_total
FROM table_name;`,
  },
  {
    id: 'case-when',
    title: 'CASE Buckets',
    category: 'Aggregation',
    description: 'Classify values into labeled buckets',
    code: `SELECT
  name,
  amount,
  CASE
    WHEN amount >= 1000 THEN 'High'
    WHEN amount >= 250 THEN 'Medium'
    ELSE 'Low'
  END AS tier
FROM table_name;`,
  },
  {
    id: 'date-month',
    title: 'Monthly Trend (strftime)',
    category: 'Dates',
    description: 'Group ISO dates by year-month using SQLite strftime',
    code: `SELECT
  strftime('%Y-%m', date_col) AS month,
  COUNT(*) AS records,
  ROUND(SUM(amount), 2) AS total
FROM table_name
WHERE date_col IS NOT NULL
GROUP BY month
ORDER BY month ASC;`,
  },
  {
    id: 'find-dupes',
    title: 'Find Duplicate Rows',
    category: 'Diagnostics',
    description: 'Spot duplicate key values in a table',
    code: `SELECT
  key_col,
  COUNT(*) AS occurrences
FROM table_name
GROUP BY key_col
HAVING COUNT(*) > 1
ORDER BY occurrences DESC;`,
  },
  {
    id: 'schema-inspect',
    title: 'Inspect Database Schema',
    category: 'Diagnostics',
    description: 'List all tables and views stored in this SQLite database',
    code: `SELECT
  type,
  name,
  sql
FROM sqlite_master
WHERE type IN ('table', 'view')
  AND name NOT LIKE 'sqlite_%'
ORDER BY type, name;`,
  },
];

/**
 * Best-effort extraction of a 1-based line number from a SQLite error message.
 */
export function getSqlErrorLine(errorMessage: string): number | null {
  const m = errorMessage.match(/\bline\s+(\d+)\b/i);
  if (!m) return null;
  const n = Number(m[1]);
  return Number.isInteger(n) && n > 0 ? n : null;
}

/**
 * Toggle SQL line comments (`-- `) across the selected lines (or current line).
 */
export function toggleSqlLineComments(
  code: string,
  selStart: number,
  selEnd: number,
): { value: string; nextStart: number; nextEnd: number } {
  const lineStart = code.lastIndexOf('\n', Math.max(0, selStart - 1)) + 1;
  const effectiveEnd = selEnd > selStart && code[selEnd - 1] === '\n' ? selEnd - 1 : selEnd;
  let lineEnd = code.indexOf('\n', effectiveEnd);
  if (lineEnd === -1) lineEnd = code.length;

  const block = code.slice(lineStart, lineEnd);
  const lines = block.split('\n');
  const nonEmpty = lines.filter((l) => l.trim().length > 0);
  const allCommented = nonEmpty.length > 0 && nonEmpty.every((l) => /^\s*--/.test(l));

  let deltaStart = 0;
  let deltaTotal = 0;
  const nextLines = lines.map((line, idx) => {
    if (line.trim().length === 0 && lines.length > 1) return line;
    if (allCommented) {
      const m = line.match(/^(\s*)-- ?/);
      if (!m) return line;
      const removed = m[0].length - m[1].length;
      if (idx === 0) deltaStart = -Math.min(removed, Math.max(0, selStart - lineStart - m[1].length));
      deltaTotal -= removed;
      return m[1] + line.slice(m[0].length);
    } else {
      if (idx === 0) deltaStart = 3;
      deltaTotal += 3;
      return `-- ${line}`;
    }
  });

  const nextBlock = nextLines.join('\n');
  return {
    value: code.slice(0, lineStart) + nextBlock + code.slice(lineEnd),
    nextStart: Math.max(lineStart, selStart + deltaStart),
    nextEnd: Math.max(lineStart, selEnd + deltaTotal),
  };
}
