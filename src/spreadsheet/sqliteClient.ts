import type { Database, SqlJsStatic } from 'sql.js';

export const SQLITE_COLUMN_TYPES = ['INTEGER', 'TEXT', 'REAL', 'NUMERIC', 'BLOB'] as const;
export type SqliteColumnType = (typeof SQLITE_COLUMN_TYPES)[number];

export interface SqliteForeignKeyRef {
  table: string;
  column: string;
}

export interface SqliteColumnInfo {
  name: string;
  type: string;
  notnull: boolean;
  pk: boolean;
  defaultValue: string | null;
  autoIncrement: boolean;
  references?: SqliteForeignKeyRef;
}

export interface NewColumnDef {
  name: string;
  type: SqliteColumnType;
  primaryKey: boolean;
  autoIncrement: boolean;
  notNull: boolean;
  defaultValue: string;
  references?: SqliteForeignKeyRef;
}

export interface SqliteTableInfo {
  name: string;
  type: 'table' | 'view';
  rowCount: number | null;
  columns: SqliteColumnInfo[];
}

export interface SqliteQueryResult {
  columns: string[];
  rows: string[][];
  rowCount: number;
  elapsedMs: number;
  statementNote?: string;
  didMutate?: boolean;
  rowsAffected?: number;
}

export interface SqliteFieldDropdownConfig {
  fieldName: string;
  enabled: boolean;
  options: string[];
}

const FIELD_DROPDOWNS_TABLE = '_foliosheets_field_dropdowns';

function normalizeDropdownOptions(raw: string[]): string[] {
  const seen = new Set<string>();
  const out: string[] = [];
  for (const item of raw) {
    const trimmed = String(item ?? '').trim();
    if (!trimmed) continue;
    const key = trimmed.toLowerCase();
    if (seen.has(key)) continue;
    seen.add(key);
    out.push(trimmed);
  }
  return out;
}

let sqlPromise: Promise<SqlJsStatic> | null = null;

async function getSqlEngine(): Promise<SqlJsStatic> {
  if (!sqlPromise) {
    sqlPromise = (async () => {
      const mod = await import('sql.js');
      const initSqlJs = mod.default;
      return initSqlJs({
        locateFile: () => './sql-wasm.wasm',
      });
    })().catch((err) => {
      sqlPromise = null;
      throw err;
    });
  }
  return sqlPromise;
}

export function escapeIdent(name: string): string {
  return `"${name.replace(/"/g, '""')}"`;
}

function formatDefaultSql(raw: string): string | null {
  const trimmed = raw.trim();
  if (!trimmed) return null;
  if (/^-?\d+(\.\d+)?$/.test(trimmed)) return trimmed;
  if (/^(null|current_timestamp|current_date|current_time)$/i.test(trimmed)) {
    return trimmed.toUpperCase();
  }
  if (/^'.*'$/.test(trimmed) || /^\(.*\)$/.test(trimmed)) {
    return trimmed;
  }
  return `'${trimmed.replace(/'/g, "''")}'`;
}

function stripSqlCommentsAndStrings(sql: string): string {
  return sql
    .replace(/--[^\n]*/g, ' ')
    .replace(/\/\*[\s\S]*?\*\//g, ' ')
    .replace(/'(?:''|[^'])*'/g, "''")
    .replace(/"(?:""|[^"])*"/g, '""')
    .replace(/`(?:``|[^`])*`/g, '``')
    .replace(/\[[^\]]*\]/g, '[]');
}

function extractLastSqlStatement(sql: string): string {
  const statements: string[] = [];
  let start = 0;
  let i = 0;
  const len = sql.length;

  while (i < len) {
    const ch = sql[i];
    const next = sql[i + 1];

    // Line comment: -- ... \n
    if (ch === '-' && next === '-') {
      i += 2;
      while (i < len && sql[i] !== '\n') i++;
      continue;
    }
    // Block comment: /* ... */
    if (ch === '/' && next === '*') {
      i += 2;
      while (i < len && !(sql[i] === '*' && sql[i + 1] === '/')) i++;
      i = Math.min(len, i + 2);
      continue;
    }
    // Single-quoted string literal
    if (ch === "'") {
      i++;
      while (i < len) {
        if (sql[i] === "'" && sql[i + 1] === "'") {
          i += 2;
          continue;
        }
        if (sql[i] === "'") {
          i++;
          break;
        }
        i++;
      }
      continue;
    }
    // Double-quoted or backtick identifier
    if (ch === '"' || ch === '`') {
      const quote = ch;
      i++;
      while (i < len) {
        if (sql[i] === quote && sql[i + 1] === quote) {
          i += 2;
          continue;
        }
        if (sql[i] === quote) {
          i++;
          break;
        }
        i++;
      }
      continue;
    }
    // Bracketed identifier: [...]
    if (ch === '[') {
      i++;
      while (i < len && sql[i] !== ']') i++;
      i = Math.min(len, i + 1);
      continue;
    }
    // Statement separator
    if (ch === ';') {
      const segment = sql.slice(start, i).trim();
      if (stripSqlCommentsAndStrings(segment).trim().length > 0) {
        statements.push(segment);
      }
      start = i + 1;
    }
    i++;
  }

  const tail = sql.slice(start).trim();
  if (stripSqlCommentsAndStrings(tail).trim().length > 0) {
    statements.push(tail);
  }
  return statements[statements.length - 1] ?? '';
}

function isReadOnlyResultStatement(sql: string): boolean {
  const cleaned = stripSqlCommentsAndStrings(sql).trim();
  if (!cleaned) return false;
  if (/^(select|with|values|explain)\b/i.test(cleaned)) return true;
  if (/^pragma\b/i.test(cleaned) && !cleaned.includes('=')) return true;
  return false;
}

function detectMutationSql(sql: string): boolean {
  const cleaned = stripSqlCommentsAndStrings(sql);
  if (
    /\b(create|alter|drop|insert|update|delete|vacuum|attach|detach|reindex|analyze)\b|\breplace\s+into\b/i.test(
      cleaned,
    )
  ) {
    return true;
  }
  if (/\bpragma\b[^;]*=/i.test(cleaned)) {
    return true;
  }
  return false;
}

export function buildCreateTableSql(tableName: string, columns: NewColumnDef[]): string {
  const cleanTable = tableName.trim();
  if (!cleanTable) {
    throw new Error('Enter a table name.');
  }
  if (columns.length === 0) {
    throw new Error('Add at least one column.');
  }

  const seen = new Set<string>();
  const validCols = columns.map((col) => {
    const colName = col.name.trim();
    if (!colName) {
      throw new Error('Every column needs a name.');
    }
    const lower = colName.toLowerCase();
    if (seen.has(lower)) {
      throw new Error(`Duplicate column name: "${colName}".`);
    }
    seen.add(lower);

    const colType = SQLITE_COLUMN_TYPES.includes(col.type) ? col.type : 'TEXT';
    return { ...col, name: colName, type: colType };
  });

  const pkCols = validCols.filter((c) => c.primaryKey);
  const singlePk = pkCols.length === 1;

  const colDefs = validCols.map((col) => {
    const parts: string[] = [escapeIdent(col.name), col.type];
    if (singlePk && col.primaryKey) {
      parts.push('PRIMARY KEY');
      if (col.autoIncrement && col.type === 'INTEGER') {
        parts.push('AUTOINCREMENT');
      }
    }
    if (col.notNull) {
      parts.push('NOT NULL');
    }
    const defSql = formatDefaultSql(col.defaultValue);
    if (defSql !== null) {
      parts.push(`DEFAULT ${defSql}`);
    }
    if (col.references && col.references.table.trim() && col.references.column.trim()) {
      parts.push(
        `REFERENCES ${escapeIdent(col.references.table.trim())}(${escapeIdent(col.references.column.trim())})`,
      );
    }
    return `  ${parts.join(' ')}`;
  });

  if (pkCols.length > 1) {
    colDefs.push(`  PRIMARY KEY (${pkCols.map((c) => escapeIdent(c.name)).join(', ')})`);
  }

  return `CREATE TABLE ${escapeIdent(cleanTable)} (\n${colDefs.join(',\n')}\n);`;
}

function formatCellValue(value: unknown): string {
  if (value === null || value === undefined) return '';
  if (value instanceof Uint8Array) return `<blob ${value.byteLength} bytes>`;
  if (typeof value === 'number' || typeof value === 'bigint') return String(value);
  return String(value);
}

export class SqliteSession {
  public readonly fileName: string;
  public readonly sourcePath: string | null;
  private _byteSize: number;
  private db: Database;

  private constructor(
    db: Database,
    fileName: string,
    byteSize: number,
    sourcePath: string | null,
  ) {
    this.db = db;
    this.fileName = fileName;
    this._byteSize = byteSize;
    this.sourcePath = sourcePath;
  }

  get byteSize(): number {
    return this._byteSize;
  }

  static async open(
    bytes: ArrayBuffer | Uint8Array,
    fileName: string,
    sourcePath: string | null = null,
  ): Promise<SqliteSession> {
    const SQL = await getSqlEngine();
    const data = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    const db = new SQL.Database(data);

    // Quick sanity check that this is actually a readable SQLite database
    try {
      db.exec('SELECT name FROM sqlite_master LIMIT 1;');
    } catch (err) {
      db.close();
      throw new Error(
        err instanceof Error
          ? `Could not open SQLite database: ${err.message}`
          : 'This file does not appear to be a valid SQLite database.',
      );
    }

    return new SqliteSession(db, fileName, data.byteLength, sourcePath);
  }

  static async createEmpty(
    fileName: string,
    sourcePath: string | null = null,
  ): Promise<SqliteSession> {
    const SQL = await getSqlEngine();
    const db = new SQL.Database();
    const exported = db.export();
    return new SqliteSession(db, fileName, exported.byteLength, sourcePath);
  }

  exportBytes(): Uint8Array {
    const bytes = this.db.export();
    this._byteSize = bytes.byteLength;
    return bytes;
  }

  listTables(): SqliteTableInfo[] {
    return this.readTables(true);
  }

  /**
   * Lightweight schema listing without SELECT COUNT(*) scans on every table.
   */
  listTableSchemas(): SqliteTableInfo[] {
    return this.readTables(false);
  }

  private readTables(includeRowCounts: boolean): SqliteTableInfo[] {
    const master = this.db.exec(
      `SELECT name, type, sql FROM sqlite_master WHERE type IN ('table', 'view') AND name NOT LIKE 'sqlite_%' AND name != '${FIELD_DROPDOWNS_TABLE}' ORDER BY type, name COLLATE NOCASE;`,
    );
    if (master.length === 0) return [];

    return master[0].values.map((row) => {
      const name = String(row[0]);
      const type = String(row[1]) === 'view' ? 'view' : 'table';
      const createSql = String(row[2] || '');
      const hasAutoIncKeyword = /\bautoincrement\b/i.test(createSql);

      let rowCount: number | null = null;
      if (includeRowCounts) {
        try {
          const countRes = this.db.exec(`SELECT COUNT(*) FROM ${escapeIdent(name)};`);
          if (countRes.length > 0 && countRes[0].values.length > 0) {
            rowCount = Number(countRes[0].values[0][0]);
          }
        } catch {
          rowCount = null;
        }
      }

      const rawColumns: Omit<SqliteColumnInfo, 'autoIncrement'>[] = [];
      let pkCount = 0;
      try {
        const infoRes = this.db.exec(`PRAGMA table_info(${escapeIdent(name)});`);
        if (infoRes.length > 0) {
          for (const colRow of infoRes[0].values) {
            const pk = Number(colRow[5]) > 0;
            if (pk) pkCount += 1;
            rawColumns.push({
              name: String(colRow[1]),
              type: String(colRow[2] || 'ANY'),
              notnull: Number(colRow[3]) === 1,
              pk,
              defaultValue:
                colRow[4] === null || colRow[4] === undefined ? null : String(colRow[4]),
            });
          }
        }
      } catch {
        // Leave columns empty if pragma fails on a virtual table
      }

      const fkByCol = new Map<string, SqliteForeignKeyRef>();
      if (type === 'table') {
        try {
          const fkRes = this.db.exec(`PRAGMA foreign_key_list(${escapeIdent(name)});`);
          if (fkRes.length > 0) {
            for (const fkRow of fkRes[0].values) {
              const fromCol = String(fkRow[3] ?? '');
              const refTable = String(fkRow[2] ?? '');
              const refCol = fkRow[4] === null || fkRow[4] === undefined ? '' : String(fkRow[4]);
              if (fromCol && refTable) {
                fkByCol.set(fromCol.toLowerCase(), {
                  table: refTable,
                  column: refCol || fromCol,
                });
              }
            }
          }
        } catch {
          // Ignore FK pragma errors on virtual tables
        }
      }

      const columns: SqliteColumnInfo[] = rawColumns.map((col) => {
        const isIntPk = pkCount === 1 && col.pk && col.type.trim().toUpperCase() === 'INTEGER';
        const ref = fkByCol.get(col.name.toLowerCase());
        return {
          ...col,
          autoIncrement:
            isIntPk || (hasAutoIncKeyword && col.pk && col.type.trim().toUpperCase().includes('INT')),
          ...(ref ? { references: ref } : {}),
        };
      });

      return { name, type, rowCount, columns };
    });
  }

  private getSingleTableRowCount(tableName: string): number | null {
    try {
      const countRes = this.db.exec(`SELECT COUNT(*) FROM ${escapeIdent(tableName)};`);
      if (countRes.length > 0 && countRes[0].values.length > 0) {
        return Number(countRes[0].values[0][0]);
      }
    } catch {
      return null;
    }
    return null;
  }

  createTable(tableName: string, columns: NewColumnDef[]): string {
    const sql = buildCreateTableSql(tableName, columns);
    this.db.run(sql);
    return sql;
  }

  insertRow(
    tableName: string,
    values: Record<string, string | number | Uint8Array | null>,
  ): number {
    const tableInfo = this.listTableSchemas().find(
      (t) => t.name === tableName && t.type === 'table',
    );
    if (!tableInfo) {
      throw new Error(`Table "${tableName}" does not exist.`);
    }

    const allowedCols = new Set(tableInfo.columns.map((c) => c.name));
    const colNames = Object.keys(values).filter((k) => allowedCols.has(k));

    if (colNames.length === 0) {
      this.db.run(`INSERT INTO ${escapeIdent(tableName)} DEFAULT VALUES;`);
    } else {
      const placeholders = colNames.map(() => '?').join(', ');
      const sql = `INSERT INTO ${escapeIdent(tableName)} (${colNames.map(escapeIdent).join(', ')}) VALUES (${placeholders});`;
      const params = colNames.map((k) => values[k]);
      this.db.run(sql, params);
    }

    return this.db.getRowsModified();
  }

  /**
   * Insert many rows atomically inside a single transaction using a prepared
   * parameterized statement. Skips generated/hidden columns via PRAGMA table_xinfo.
   */
  bulkInsertRows(
    tableName: string,
    columnNames: string[],
    rows: Array<Array<string | number | Uint8Array | null>>,
  ): number {
    const tableInfo = this.listTableSchemas().find(
      (t) => t.name === tableName && t.type === 'table',
    );
    if (!tableInfo) {
      throw new Error(`Table "${tableName}" does not exist.`);
    }
    const insertableSet = new Set(this.getInsertableColumns(tableName));
    const validColIndices: number[] = [];
    const validColNames: string[] = [];
    for (let i = 0; i < columnNames.length; i++) {
      const col = columnNames[i];
      if (!insertableSet.has(col)) {
        throw new Error(`Column "${col}" is not insertable on table "${tableName}".`);
      }
      validColIndices.push(i);
      validColNames.push(col);
    }
    if (rows.length === 0) return 0;

    const sql =
      validColNames.length === 0
        ? `INSERT INTO ${escapeIdent(tableName)} DEFAULT VALUES;`
        : `INSERT INTO ${escapeIdent(tableName)} (${validColNames.map(escapeIdent).join(', ')}) VALUES (${validColNames.map(() => '?').join(', ')});`;

    this.db.run('BEGIN TRANSACTION;');
    let inserted = 0;
    try {
      if (validColNames.length === 0) {
        for (let r = 0; r < rows.length; r++) {
          this.db.run(sql);
          inserted += 1;
        }
      } else {
        const stmt = this.db.prepare(sql);
        try {
          for (const row of rows) {
            const params = validColIndices.map((idx) => (idx < row.length ? row[idx] : null));
            stmt.run(params);
            inserted += 1;
          }
        } finally {
          stmt.free();
        }
      }
      this.db.run('COMMIT;');
      return inserted;
    } catch (err) {
      try {
        this.db.run('ROLLBACK;');
      } catch {
        // Ignore rollback failure if transaction already aborted
      }
      throw err;
    }
  }

  /**
   * Atomically create a new table and insert all rows inside a single transaction.
   * Rolls back the table creation if any row violates constraints (e.g. NOT NULL / PK).
   */
  createTableAndInsertRows(
    tableName: string,
    columns: NewColumnDef[],
    insertColumnNames: string[],
    rows: Array<Array<string | number | Uint8Array | null>>,
  ): { sql: string; inserted: number } {
    const cleanTable = tableName.trim();
    if (!cleanTable) {
      throw new Error('Enter a table name.');
    }
    if (/^sqlite_/i.test(cleanTable)) {
      throw new Error('Table names starting with "sqlite_" are reserved by SQLite.');
    }
    const existing = this.listTableSchemas();
    if (existing.some((t) => t.name.toLowerCase() === cleanTable.toLowerCase())) {
      throw new Error(`A table or view named "${cleanTable}" already exists.`);
    }

    const ddl = buildCreateTableSql(cleanTable, columns);
    this.db.run('BEGIN TRANSACTION;');
    let inserted = 0;
    try {
      this.db.run(ddl);
      if (rows.length > 0 && insertColumnNames.length > 0) {
        const sql = `INSERT INTO ${escapeIdent(cleanTable)} (${insertColumnNames.map(escapeIdent).join(', ')}) VALUES (${insertColumnNames.map(() => '?').join(', ')});`;
        const stmt = this.db.prepare(sql);
        try {
          for (const row of rows) {
            const params = insertColumnNames.map((_, idx) => (idx < row.length ? row[idx] : null));
            stmt.run(params);
            inserted += 1;
          }
        } finally {
          stmt.free();
        }
      }
      this.db.run('COMMIT;');
      return { sql: ddl, inserted };
    } catch (err) {
      try {
        this.db.run('ROLLBACK;');
      } catch {
        // Ignore rollback failure if transaction already aborted
      }
      throw err;
    }
  }

  renameTable(oldName: string, newName: string): void {
    const cleanNew = newName.trim();
    if (!cleanNew) {
      throw new Error('Enter a new table name.');
    }
    if (/^sqlite_/i.test(cleanNew)) {
      throw new Error('Table names starting with "sqlite_" are reserved by SQLite.');
    }
    if (oldName === cleanNew) {
      return;
    }
    const existing = this.listTableSchemas();
    if (!existing.some((t) => t.name === oldName)) {
      throw new Error(`Table "${oldName}" does not exist.`);
    }
    if (
      cleanNew.toLowerCase() !== oldName.toLowerCase() &&
      existing.some((t) => t.name.toLowerCase() === cleanNew.toLowerCase())
    ) {
      throw new Error(`A table or view named "${cleanNew}" already exists.`);
    }
    this.db.run(`ALTER TABLE ${escapeIdent(oldName)} RENAME TO ${escapeIdent(cleanNew)};`);
  }

  dropTable(name: string, kind: 'table' | 'view' = 'table'): void {
    const keyword = kind === 'view' ? 'VIEW' : 'TABLE';
    this.db.run(`DROP ${keyword} IF EXISTS ${escapeIdent(name)};`);
  }

  addColumn(
    tableName: string,
    col: {
      name: string;
      type: SqliteColumnType;
      notNull?: boolean;
      defaultValue?: string;
      references?: SqliteForeignKeyRef;
    },
  ): void {
    const cleanCol = col.name.trim();
    if (!cleanCol) {
      throw new Error('Enter a column name.');
    }
    const tableInfo = this.listTableSchemas().find(
      (t) => t.name === tableName && t.type === 'table',
    );
    if (!tableInfo) {
      throw new Error(`Table "${tableName}" does not exist.`);
    }
    if (tableInfo.columns.some((c) => c.name.toLowerCase() === cleanCol.toLowerCase())) {
      throw new Error(`Column "${cleanCol}" already exists in "${tableName}".`);
    }

    const colType = SQLITE_COLUMN_TYPES.includes(col.type) ? col.type : 'TEXT';
    const parts: string[] = [escapeIdent(cleanCol), colType];
    const defSql = formatDefaultSql(col.defaultValue ?? '');

    if (col.notNull && defSql === null && (this.getSingleTableRowCount(tableName) ?? 0) > 0) {
      throw new Error(
        'SQLite requires a default value when adding a NOT NULL column to a table that already has rows.',
      );
    }
    if (col.notNull) parts.push('NOT NULL');
    if (defSql !== null) parts.push(`DEFAULT ${defSql}`);
    if (col.references && col.references.table.trim() && col.references.column.trim()) {
      parts.push(
        `REFERENCES ${escapeIdent(col.references.table.trim())}(${escapeIdent(col.references.column.trim())})`,
      );
    }

    this.db.run(`ALTER TABLE ${escapeIdent(tableName)} ADD COLUMN ${parts.join(' ')};`);
  }

  /**
   * Collect sorted unique non-null values for a relational field across the entire DB file
   * (starting with its referenced parent table/column, plus any other tables sharing that column name).
   */
  getDistinctValuesAcrossDb(
    columnName: string,
    refHint?: SqliteForeignKeyRef,
    limit = 300,
    preloadedTables?: SqliteTableInfo[],
  ): { values: string[]; sources: string[] } {
    const safeLimit = Math.max(1, Math.min(1000, Math.floor(limit) || 300));
    const allTables = (preloadedTables ?? this.listTableSchemas()).filter(
      (t) => t.type === 'table',
    );
    const seen = new Set<string>();
    const values: string[] = [];
    const sources: string[] = [];
    const queriedTables = new Set<string>();

    const collectFrom = (tblName: string, colName: string) => {
      const key = `${tblName.toLowerCase()}.${colName.toLowerCase()}`;
      if (queriedTables.has(key) || values.length >= safeLimit) return;
      queriedTables.add(key);
      try {
        const res = this.db.exec(
          `SELECT DISTINCT ${escapeIdent(colName)} FROM ${escapeIdent(tblName)} WHERE ${escapeIdent(colName)} IS NOT NULL LIMIT ${safeLimit};`,
        );
        if (res.length > 0 && res[0].values.length > 0) {
          let addedAny = false;
          for (const row of res[0].values) {
            const raw = row[0];
            if (raw === null || raw === undefined) continue;
            if (raw instanceof Uint8Array) continue;
            const str = String(raw);
            if (!seen.has(str)) {
              seen.add(str);
              values.push(str);
              addedAny = true;
              if (values.length >= safeLimit) break;
            }
          }
          if (addedAny) sources.push(`${tblName}.${colName}`);
        }
      } catch {
        // Skip unreadable tables safely
      }
    };

    if (refHint && refHint.table && refHint.column) {
      const matchedParent = allTables.find(
        (t) => t.name.toLowerCase() === refHint.table.toLowerCase(),
      );
      const matchedParentCol = matchedParent?.columns.find(
        (c) => c.name.toLowerCase() === refHint.column.toLowerCase(),
      );
      if (matchedParent && matchedParentCol) {
        collectFrom(matchedParent.name, matchedParentCol.name);
      }
    }

    const colLower = columnName.toLowerCase();
    for (const tbl of allTables) {
      const matchedCol = tbl.columns.find((c) => c.name.toLowerCase() === colLower);
      if (matchedCol) {
        collectFrom(tbl.name, matchedCol.name);
      }
    }

    values.sort((a, b) => a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' }));
    return { values, sources };
  }

  private hasFieldDropdownsTable(): boolean {
    const res = this.db.exec(
      `SELECT name FROM sqlite_master WHERE type = 'table' AND name = '${FIELD_DROPDOWNS_TABLE}';`,
    );
    return res.length > 0 && res[0].values.length > 0;
  }

  private ensureFieldDropdownsTable(): void {
    this.db.run(
      `CREATE TABLE IF NOT EXISTS ${escapeIdent(FIELD_DROPDOWNS_TABLE)} (
        "field_key" TEXT PRIMARY KEY,
        "field_name" TEXT NOT NULL,
        "enabled" INTEGER NOT NULL DEFAULT 1,
        "options_json" TEXT NOT NULL DEFAULT '[]',
        "updated_at" TEXT NOT NULL
      );`,
    );
  }

  /**
   * Read all custom field dropdown configurations stored inside this database file.
   * Returns an empty map without modifying the database if none have been saved yet.
   */
  getFieldDropdowns(): Record<string, SqliteFieldDropdownConfig> {
    if (!this.hasFieldDropdownsTable()) return {};
    const out: Record<string, SqliteFieldDropdownConfig> = {};
    try {
      const res = this.db.exec(
        `SELECT "field_key", "field_name", "enabled", "options_json" FROM ${escapeIdent(FIELD_DROPDOWNS_TABLE)};`,
      );
      if (res.length === 0) return out;
      for (const row of res[0].values) {
        const key = String(row[0] ?? '').trim().toLowerCase();
        if (!key) continue;
        const fieldName = String(row[1] ?? key);
        const enabled = Number(row[2]) === 1;
        let parsed: string[] = [];
        try {
          const json = JSON.parse(String(row[3] ?? '[]'));
          if (Array.isArray(json)) {
            parsed = normalizeDropdownOptions(json.map(String));
          }
        } catch {
          parsed = [];
        }
        out[key] = { fieldName, enabled, options: parsed };
      }
    } catch {
      return {};
    }
    return out;
  }

  setFieldDropdown(
    fieldName: string,
    config: { enabled: boolean; options: string[] },
  ): SqliteFieldDropdownConfig {
    const cleanName = fieldName.trim();
    if (!cleanName) {
      throw new Error('Field name is required.');
    }
    const key = cleanName.toLowerCase();
    const normalized = normalizeDropdownOptions(config.options);

    if (!config.enabled && normalized.length === 0 && !this.hasFieldDropdownsTable()) {
      return { fieldName: cleanName, enabled: false, options: [] };
    }

    this.ensureFieldDropdownsTable();
    const now = new Date().toISOString();
    const stmt = this.db.prepare(
      `INSERT INTO ${escapeIdent(FIELD_DROPDOWNS_TABLE)} ("field_key", "field_name", "enabled", "options_json", "updated_at")
       VALUES (?, ?, ?, ?, ?)
       ON CONFLICT("field_key") DO UPDATE SET
         "field_name" = excluded."field_name",
         "enabled" = excluded."enabled",
         "options_json" = excluded."options_json",
         "updated_at" = excluded."updated_at";`,
    );
    try {
      stmt.run([key, cleanName, config.enabled ? 1 : 0, JSON.stringify(normalized), now]);
    } finally {
      stmt.free();
    }
    return { fieldName: cleanName, enabled: config.enabled, options: normalized };
  }

  addFieldDropdownOption(fieldName: string, option: string): SqliteFieldDropdownConfig {
    const trimmed = option.trim();
    if (!trimmed) {
      throw new Error('Enter an option value.');
    }
    const current = this.getFieldDropdowns()[fieldName.trim().toLowerCase()];
    const existingOptions = current?.options ?? [];
    return this.setFieldDropdown(fieldName, {
      enabled: true,
      options: [...existingOptions, trimmed],
    });
  }

  removeFieldDropdownOption(fieldName: string, option: string): SqliteFieldDropdownConfig {
    const current = this.getFieldDropdowns()[fieldName.trim().toLowerCase()];
    const existingOptions = current?.options ?? [];
    const targetLower = option.trim().toLowerCase();
    const nextOptions = existingOptions.filter((opt) => opt.toLowerCase() !== targetLower);
    return this.setFieldDropdown(fieldName, {
      enabled: current?.enabled ?? true,
      options: nextOptions,
    });
  }

  dropColumn(tableName: string, columnName: string): { warnings: string[] } {
    const tableInfo = this.listTableSchemas().find(
      (t) => t.name === tableName && t.type === 'table',
    );
    if (!tableInfo) {
      throw new Error(`Table "${tableName}" does not exist.`);
    }
    if (!tableInfo.columns.some((c) => c.name === columnName)) {
      throw new Error(`Column "${columnName}" does not exist in "${tableName}".`);
    }
    if (tableInfo.columns.length <= 1) {
      throw new Error('Cannot delete the only remaining column in a table.');
    }

    try {
      this.db.run(
        `ALTER TABLE ${escapeIdent(tableName)} DROP COLUMN ${escapeIdent(columnName)};`,
      );
      return { warnings: [] };
    } catch {
      // Fall back to safe transactional table rebuild (handles PK/UNIQUE/indexed columns)
      return this.rebuildTableSchema(tableName, (cols) =>
        cols
          .filter((c) => c.name !== columnName)
          .map((c) => ({ ...c, sourceName: c.name })),
      );
    }
  }

  updateColumn(
    tableName: string,
    oldColumnName: string,
    updates: {
      newName?: string;
      type?: string;
      notNull?: boolean;
      defaultValue?: string | null;
    },
  ): { warnings: string[] } {
    const tableInfo = this.listTableSchemas().find(
      (t) => t.name === tableName && t.type === 'table',
    );
    if (!tableInfo) {
      throw new Error(`Table "${tableName}" does not exist.`);
    }
    const targetCol = tableInfo.columns.find((c) => c.name === oldColumnName);
    if (!targetCol) {
      throw new Error(`Column "${oldColumnName}" does not exist in "${tableName}".`);
    }

    const nextName = (updates.newName ?? oldColumnName).trim();
    if (!nextName) {
      throw new Error('Column name cannot be empty.');
    }
    if (
      nextName.toLowerCase() !== oldColumnName.toLowerCase() &&
      tableInfo.columns.some((c) => c.name.toLowerCase() === nextName.toLowerCase())
    ) {
      throw new Error(`Column "${nextName}" already exists in "${tableName}".`);
    }

    const nextType = (updates.type ?? targetCol.type).trim() || 'TEXT';
    const nextNotNull = updates.notNull ?? targetCol.notnull;
    const nextDefault =
      updates.defaultValue !== undefined ? updates.defaultValue : targetCol.defaultValue;

    return this.rebuildTableSchema(tableName, (cols) =>
      cols.map((c) => {
        if (c.name !== oldColumnName) {
          return { ...c, sourceName: c.name };
        }
        const formattedDefault =
          nextDefault === null || nextDefault.trim() === ''
            ? null
            : formatDefaultSql(nextDefault);
        return {
          ...c,
          name: nextName,
          type: nextType,
          notnull: nextNotNull,
          defaultValue: formattedDefault,
          autoIncrement: c.autoIncrement && nextType.toUpperCase() === 'INTEGER',
          sourceName: oldColumnName,
        };
      }),
    );
  }

  /**
   * Reorder columns in an existing table inside a single atomic transaction,
   * preserving all row data, primary keys (including composite order and
   * AUTOINCREMENT), NOT NULL, DEFAULT, foreign keys, indexes, and triggers.
   */
  reorderColumns(tableName: string, orderedColumnNames: string[]): { warnings: string[]; changed: boolean } {
    const tableInfo = this.listTableSchemas().find(
      (t) => t.name === tableName && t.type === 'table',
    );
    if (!tableInfo) {
      throw new Error(`Table "${tableName}" does not exist.`);
    }

    const existingNames = tableInfo.columns.map((c) => c.name);
    if (orderedColumnNames.length !== existingNames.length) {
      throw new Error('Column order must include every column in the table exactly once.');
    }

    const existingSet = new Set(existingNames);
    const seen = new Set<string>();
    for (const name of orderedColumnNames) {
      if (!existingSet.has(name)) {
        throw new Error(`Column "${name}" does not exist in "${tableName}".`);
      }
      if (seen.has(name)) {
        throw new Error(`Duplicate column "${name}" in requested column order.`);
      }
      seen.add(name);
    }

    const unchanged = existingNames.every((name, idx) => name === orderedColumnNames[idx]);
    if (unchanged) {
      return { warnings: [], changed: false };
    }

    const res = this.rebuildTableSchema(tableName, (cols) => {
      const byName = new Map(cols.map((c) => [c.name, c]));
      return orderedColumnNames.map((name) => {
        const col = byName.get(name)!;
        return { ...col, sourceName: col.name };
      });
    });

    return { warnings: res.warnings, changed: true };
  }

  private rebuildTableSchema(
    tableName: string,
    transform: (
      cols: Array<{
        name: string;
        type: string;
        notnull: boolean;
        defaultValue: string | null;
        pkOrder: number;
        autoIncrement: boolean;
      }>,
    ) => Array<{
      name: string;
      type: string;
      notnull: boolean;
      defaultValue: string | null;
      pkOrder: number;
      autoIncrement: boolean;
      sourceName: string;
    }>,
  ): { warnings: string[] } {
    const warnings: string[] = [];

    const masterStmt = this.db.prepare(
      "SELECT sql FROM sqlite_master WHERE type = 'table' AND name = ?;",
    );
    let createSql = '';
    try {
      masterStmt.bind([tableName]);
      if (masterStmt.step()) {
        createSql = String(masterStmt.get()[0] ?? '');
      }
    } finally {
      masterStmt.free();
    }
    const hasAutoIncKeyword = /\bautoincrement\b/i.test(createSql);

    const infoRes = this.db.exec(`PRAGMA table_info(${escapeIdent(tableName)});`);
    if (infoRes.length === 0 || infoRes[0].values.length === 0) {
      throw new Error(`Could not inspect columns for "${tableName}".`);
    }

    const originalCols = infoRes[0].values.map((colRow) => {
      const pkOrder = Number(colRow[5]);
      const colType = String(colRow[2] || 'TEXT');
      return {
        name: String(colRow[1]),
        type: colType,
        notnull: Number(colRow[3]) === 1,
        defaultValue:
          colRow[4] === null || colRow[4] === undefined ? null : String(colRow[4]),
        pkOrder,
        autoIncrement: hasAutoIncKeyword && pkOrder > 0 && colType.toUpperCase() === 'INTEGER',
      };
    });

    const nextCols = transform(originalCols);
    if (nextCols.length === 0) {
      throw new Error('A table must keep at least one column.');
    }

    // Save non-auto indexes & triggers attached to this table
    const extrasStmt = this.db.prepare(
      "SELECT type, name, sql FROM sqlite_master WHERE tbl_name = ? AND type IN ('index', 'trigger') AND sql IS NOT NULL;",
    );
    const savedExtras: Array<{ type: string; name: string; sql: string }> = [];
    try {
      extrasStmt.bind([tableName]);
      while (extrasStmt.step()) {
        const r = extrasStmt.get();
        savedExtras.push({
          type: String(r[0]),
          name: String(r[1]),
          sql: String(r[2]),
        });
      }
    } finally {
      extrasStmt.free();
    }

    const originalFkMap = new Map<string, SqliteForeignKeyRef>();
    try {
      const fkRes = this.db.exec(`PRAGMA foreign_key_list(${escapeIdent(tableName)});`);
      if (fkRes.length > 0) {
        for (const fkRow of fkRes[0].values) {
          const fromCol = String(fkRow[3] ?? '');
          const refTable = String(fkRow[2] ?? '');
          const refCol = fkRow[4] === null || fkRow[4] === undefined ? '' : String(fkRow[4]);
          if (fromCol && refTable) {
            originalFkMap.set(fromCol.toLowerCase(), {
              table: refTable,
              column: refCol || fromCol,
            });
          }
        }
      }
    } catch {
      // Ignore FK lookup errors
    }

    const pkCols = nextCols
      .filter((c) => c.pkOrder > 0)
      .sort((a, b) => a.pkOrder - b.pkOrder);
    const singlePk = pkCols.length === 1;

    const ddlLines = nextCols.map((c) => {
      const parts: string[] = [escapeIdent(c.name), c.type || 'TEXT'];
      if (singlePk && c.pkOrder > 0) {
        parts.push('PRIMARY KEY');
        if (c.autoIncrement && c.type.toUpperCase() === 'INTEGER') {
          parts.push('AUTOINCREMENT');
        }
      }
      if (c.notnull) parts.push('NOT NULL');
      if (c.defaultValue !== null && c.defaultValue.trim() !== '') {
        parts.push(`DEFAULT ${c.defaultValue}`);
      }
      const fkRef = originalFkMap.get(c.sourceName.toLowerCase());
      if (fkRef) {
        parts.push(
          `REFERENCES ${escapeIdent(fkRef.table)}(${escapeIdent(fkRef.column)})`,
        );
      }
      return `  ${parts.join(' ')}`;
    });

    if (pkCols.length > 1) {
      ddlLines.push(`  PRIMARY KEY (${pkCols.map((c) => escapeIdent(c.name)).join(', ')})`);
    }

    const tmpName = `__foliosheets_tmp_${Date.now().toString(36)}`;
    const targetColList = nextCols.map((c) => escapeIdent(c.name)).join(', ');
    const sourceColList = nextCols.map((c) => escapeIdent(c.sourceName)).join(', ');

    let prevForeignKeysOn = false;
    try {
      const fkState = this.db.exec('PRAGMA foreign_keys;');
      if (fkState.length > 0 && fkState[0].values.length > 0) {
        prevForeignKeysOn = Number(fkState[0].values[0][0]) === 1;
      }
    } catch {
      prevForeignKeysOn = false;
    }

    this.db.run('PRAGMA foreign_keys = OFF;');
    this.db.run('BEGIN TRANSACTION;');
    try {
      this.db.run(`CREATE TABLE ${escapeIdent(tmpName)} (\n${ddlLines.join(',\n')}\n);`);
      this.db.run(
        `INSERT INTO ${escapeIdent(tmpName)} (${targetColList}) SELECT ${sourceColList} FROM ${escapeIdent(tableName)};`,
      );
      this.db.run(`DROP TABLE ${escapeIdent(tableName)};`);
      this.db.run(`ALTER TABLE ${escapeIdent(tmpName)} RENAME TO ${escapeIdent(tableName)};`);

      for (const extra of savedExtras) {
        try {
          this.db.run(ensureTrailingSemicolon(extra.sql));
        } catch {
          warnings.push(
            `${extra.type === 'index' ? 'Index' : 'Trigger'} "${extra.name}" could not be recreated after schema change.`,
          );
        }
      }

      this.db.run('COMMIT;');
    } catch (err) {
      try {
        this.db.run('ROLLBACK;');
      } catch {
        // Ignore rollback errors if transaction already aborted
      }
      throw err;
    } finally {
      this.db.run(prevForeignKeysOn ? 'PRAGMA foreign_keys = ON;' : 'PRAGMA foreign_keys = OFF;');
    }

    return { warnings };
  }

  runQuery(sql: string): SqliteQueryResult {
    const trimmed = sql.trim();
    if (!trimmed) {
      throw new Error('Enter a SQL query to run.');
    }

    const didMutate = detectMutationSql(trimmed);
    const start = performance.now();
    const results = this.db.exec(trimmed);
    const elapsedMs = Math.round((performance.now() - start) * 10) / 10;
    const rowsAffected = didMutate ? this.db.getRowsModified() : undefined;

    if (results.length === 0) {
      // sql.js db.exec() returns [] when a SELECT/WITH/PRAGMA query yields 0 rows.
      // Prepare the last read-only statement (without stepping) to preserve column headers.
      const lastStmt = extractLastSqlStatement(trimmed);
      if (lastStmt && isReadOnlyResultStatement(lastStmt)) {
        try {
          const stmt = this.db.prepare(lastStmt);
          try {
            const cols = stmt.getColumnNames().map(String);
            if (cols.length > 0) {
              return {
                columns: cols,
                rows: [],
                rowCount: 0,
                elapsedMs,
                didMutate,
                rowsAffected,
              };
            }
          } finally {
            stmt.free();
          }
        } catch {
          // Fall through to standard empty-result note if headers cannot be inspected.
        }
      }

      let note = 'Query ran with no result rows returned.';
      if (didMutate) {
        if (/\b(create|alter|drop)\b/i.test(stripSqlCommentsAndStrings(trimmed))) {
          note = 'Schema updated and database refreshed.';
        } else if (typeof rowsAffected === 'number' && rowsAffected > 0) {
          note = `Query executed · ${rowsAffected.toLocaleString()} ${rowsAffected === 1 ? 'row' : 'rows'} affected.`;
        } else {
          note = 'Statement executed successfully.';
        }
      }
      return {
        columns: [],
        rows: [],
        rowCount: 0,
        elapsedMs,
        statementNote: note,
        didMutate,
        rowsAffected,
      };
    }

    // Use the last result set returned (e.g., if user ran multiple statements)
    const last = results[results.length - 1];
    const columns = last.columns.map(String);
    const rows = last.values.map((r) => r.map(formatCellValue));

    return {
      columns,
      rows,
      rowCount: rows.length,
      elapsedMs,
      didMutate,
      rowsAffected,
    };
  }

  buildSelectPreview(tableName: string, limit = 500): string {
    return `SELECT * FROM ${escapeIdent(tableName)} LIMIT ${limit};`;
  }

  /**
   * Generate a SQLite-compatible .sql dump of the entire database (schema + data)
   * or structure only (tables, views, indexes, and triggers).
   */
  exportSqlDump(options: { includeData: boolean }): string {
    const { includeData } = options;
    const lines: string[] = [
      `-- SQLite SQL Dump (${includeData ? 'Full database: structure and data' : 'Structure only: schema'})`,
      `-- Database: ${this.fileName}`,
      `-- Exported: ${new Date().toISOString()}`,
      '',
      'PRAGMA foreign_keys=OFF;',
      'BEGIN TRANSACTION;',
      '',
    ];

    const tableRes = this.db.exec(
      `SELECT name, sql FROM sqlite_master WHERE type = 'table' AND name NOT LIKE 'sqlite_%' AND name != '${FIELD_DROPDOWNS_TABLE}' AND sql IS NOT NULL ORDER BY rowid;`,
    );
    const tables: Array<{ name: string; sql: string }> =
      tableRes.length > 0
        ? tableRes[0].values.map((r) => ({
            name: String(r[0]),
            sql: String(r[1]),
          }))
        : [];

    if (tables.length === 0) {
      lines.push('-- (No user tables found in this database)');
      lines.push('');
    }

    for (const tbl of tables) {
      lines.push(`-- Table: ${tbl.name}`);
      lines.push(ensureTrailingSemicolon(tbl.sql));

      if (includeData) {
        const colNames = this.getInsertableColumns(tbl.name);
        if (colNames.length > 0) {
          const colList = colNames.map(escapeIdent).join(', ');
          const stmt = this.db.prepare(
            `SELECT ${colList} FROM ${escapeIdent(tbl.name)};`,
          );
          try {
            let rowCount = 0;
            while (stmt.step()) {
              const row = stmt.get();
              const vals = row.map(formatSqlLiteral).join(', ');
              lines.push(
                `INSERT INTO ${escapeIdent(tbl.name)} (${colList}) VALUES (${vals});`,
              );
              rowCount += 1;
            }
            if (rowCount === 0) {
              lines.push(`-- (0 rows)`);
            }
          } finally {
            stmt.free();
          }
        }
      }
      lines.push('');
    }

    if (includeData) {
      const seqCheck = this.db.exec(
        "SELECT name FROM sqlite_master WHERE type = 'table' AND name = 'sqlite_sequence';",
      );
      if (seqCheck.length > 0 && seqCheck[0].values.length > 0) {
        const seqRows = this.db.exec('SELECT name, seq FROM sqlite_sequence;');
        if (seqRows.length > 0 && seqRows[0].values.length > 0) {
          lines.push('-- AUTOINCREMENT sequences');
          lines.push('DELETE FROM "sqlite_sequence";');
          for (const r of seqRows[0].values) {
            lines.push(
              `INSERT INTO "sqlite_sequence" ("name", "seq") VALUES (${formatSqlLiteral(r[0])}, ${formatSqlLiteral(r[1])});`,
            );
          }
          lines.push('');
        }
      }
    }

    // Views after tables so dependencies resolve cleanly
    const viewRes = this.db.exec(
      "SELECT name, sql FROM sqlite_master WHERE type = 'view' AND sql IS NOT NULL ORDER BY rowid;",
    );
    if (viewRes.length > 0 && viewRes[0].values.length > 0) {
      lines.push('-- Views');
      for (const r of viewRes[0].values) {
        lines.push(ensureTrailingSemicolon(String(r[1])));
      }
      lines.push('');
    }

    // Indexes after data inserts for fast bulk restore
    const idxRes = this.db.exec(
      "SELECT name, sql FROM sqlite_master WHERE type = 'index' AND name NOT LIKE 'sqlite_%' AND sql IS NOT NULL ORDER BY rowid;",
    );
    if (idxRes.length > 0 && idxRes[0].values.length > 0) {
      lines.push('-- Indexes');
      for (const r of idxRes[0].values) {
        lines.push(ensureTrailingSemicolon(String(r[1])));
      }
      lines.push('');
    }

    // Triggers last so they don't fire during bulk INSERT restore
    const trigRes = this.db.exec(
      "SELECT name, sql FROM sqlite_master WHERE type = 'trigger' AND sql IS NOT NULL ORDER BY rowid;",
    );
    if (trigRes.length > 0 && trigRes[0].values.length > 0) {
      lines.push('-- Triggers');
      for (const r of trigRes[0].values) {
        lines.push(ensureTrailingSemicolon(String(r[1])));
      }
      lines.push('');
    }

    lines.push('COMMIT;');
    lines.push('PRAGMA foreign_keys=ON;');
    lines.push('');

    return lines.join('\n');
  }

  private getInsertableColumns(tableName: string): string[] {
    try {
      // PRAGMA table_xinfo excludes virtual/stored generated columns (hidden !== 0)
      const xinfo = this.db.exec(`PRAGMA table_xinfo(${escapeIdent(tableName)});`);
      if (xinfo.length > 0 && xinfo[0].values.length > 0) {
        return xinfo[0].values
          .filter((row) => Number(row[6] ?? 0) === 0)
          .map((row) => String(row[1]));
      }
    } catch {
      // Fall back to PRAGMA table_info below
    }
    const info = this.db.exec(`PRAGMA table_info(${escapeIdent(tableName)});`);
    if (info.length === 0) return [];
    return info[0].values.map((row) => String(row[1]));
  }

  close(): void {
    try {
      this.db.close();
    } catch {
      // Ignore double-close
    }
  }
}

function ensureTrailingSemicolon(sql: string): string {
  const trimmed = sql.trim();
  return trimmed.endsWith(';') ? trimmed : `${trimmed};`;
}

function bytesToHex(bytes: Uint8Array): string {
  let out = '';
  for (let i = 0; i < bytes.byteLength; i++) {
    out += bytes[i].toString(16).padStart(2, '0').toUpperCase();
  }
  return out;
}

function formatSqlLiteral(value: unknown): string {
  if (value === null || value === undefined) return 'NULL';
  if (typeof value === 'number') {
    return Number.isFinite(value) ? String(value) : 'NULL';
  }
  if (typeof value === 'bigint') return String(value);
  if (value instanceof Uint8Array) return `X'${bytesToHex(value)}'`;
  const str = String(value);
  if (str.includes('\0')) {
    return str
      .split('\0')
      .map((part) => `'${part.replace(/'/g, "''")}'`)
      .join(' || char(0) || ');
  }
  return `'${str.replace(/'/g, "''")}'`;
}

export function deriveSqlDumpFileName(dbFileName: string, includeData: boolean): string {
  const base = dbFileName.replace(/\.(db|sqlite3?|s3db)$/i, '').trim() || 'database';
  return includeData ? `${base}.sql` : `${base}-schema.sql`;
}

export function inferSheetNameFromSql(sql: string, fallback = 'SQL Query'): string {
  const match = sql.match(/\bfrom\s+(?:"([^"]+)"|`([^`]+)`|\[([^\]]+)\]|([A-Za-z_][A-Za-z0-9_]*))/i);
  const raw = match ? (match[1] || match[2] || match[3] || match[4]) : '';
  const clean = raw.trim().slice(0, 32);
  return clean || fallback;
}

/**
 * Convert a sheet/table/header label into a clean SQLite-friendly identifier.
 */
export function sanitizeSqlIdentifier(raw: string, fallback = 'column'): string {
  let cleaned = raw
    .trim()
    .replace(/[\s\-/.]+/g, '_')
    .replace(/[^A-Za-z0-9_]/g, '')
    .replace(/_+/g, '_')
    .replace(/^_+|_+$/g, '');
  if (!cleaned) cleaned = fallback;
  if (/^\d/.test(cleaned)) cleaned = `c_${cleaned}`;
  if (/^sqlite_/i.test(cleaned)) cleaned = `tbl_${cleaned}`;
  return cleaned;
}

/**
 * Infer a reasonable SQLite column type from sample cell values.
 * Checks up to 500 non-empty samples; skips null/undefined/blank/error values.
 */
export function inferSqliteColumnType(
  values: Array<string | number | boolean | null | { error: string }>,
): SqliteColumnType {
  let seen = 0;
  let allInt = true;
  let allReal = true;

  for (const val of values) {
    if (seen >= 500) break;
    if (val === null || val === undefined) continue;
    if (typeof val === 'object' && 'error' in val) continue;
    if (typeof val === 'boolean') {
      seen += 1;
      allReal = true;
      continue;
    }
    if (typeof val === 'number') {
      if (!Number.isFinite(val)) continue;
      seen += 1;
      if (!Number.isInteger(val)) allInt = false;
      continue;
    }
    const str = String(val).trim();
    if (!str) continue;
    seen += 1;
    // Preserve leading-zero codes (e.g. ZIP codes, SKUs like "00123") as TEXT
    if (/^0\d+$/.test(str)) {
      allInt = false;
      allReal = false;
      break;
    }
    if (/^-?\d+$/.test(str)) {
      continue;
    }
    if (/^-?\d+\.\d+$/.test(str)) {
      allInt = false;
      continue;
    }
    allInt = false;
    allReal = false;
    break;
  }

  if (seen === 0) return 'TEXT';
  if (allInt) return 'INTEGER';
  if (allReal) return 'REAL';
  return 'TEXT';
}

/**
 * Coerce a spreadsheet evaluated value into a SQLite parameter value for the target column affinity.
 */
export function coerceValueForSqlite(
  raw: string | number | boolean | null | { error: string },
  targetType: string,
  options?: { emptyAsNull?: boolean; formattedText?: string },
): string | number | null {
  const emptyAsNull = options?.emptyAsNull ?? true;
  const upperType = targetType.trim().toUpperCase();
  const isInt = upperType.includes('INT');
  const isNum = isInt || upperType.includes('REAL') || upperType.includes('FLOA') || upperType.includes('DOUB') || upperType.includes('NUM') || upperType.includes('DEC');

  if (raw === null || raw === undefined) {
    return emptyAsNull ? null : isNum ? null : '';
  }
  if (typeof raw === 'object' && 'error' in raw) {
    return isNum ? null : emptyAsNull ? null : raw.error;
  }
  if (typeof raw === 'boolean') {
    if (isNum) return raw ? 1 : 0;
    return raw ? 'true' : 'false';
  }
  if (typeof raw === 'number') {
    if (!Number.isFinite(raw)) return null;
    if (isInt) return Math.round(raw);
    if (isNum) return raw;
    return options?.formattedText !== undefined ? options.formattedText : String(raw);
  }
  const str = options?.formattedText !== undefined ? options.formattedText : String(raw);
  if (str.trim() === '') {
    return emptyAsNull ? null : isNum ? null : '';
  }
  if (isNum) {
    const cleaned = str.trim().replace(/[$,%\s]/g, '').replace(/,/g, '');
    if (/^-?\d+(\.\d+)?$/.test(cleaned)) {
      const parsed = Number(cleaned);
      if (Number.isFinite(parsed)) {
        return isInt ? Math.round(parsed) : parsed;
      }
    }
    return str;
  }
  return str;
}

/**
 * Move an item within an array by -1 (up) or +1 (down), returning the original
 * array reference if the move is out of bounds.
 */
export function moveItemByOffset<T>(items: T[], index: number, delta: -1 | 1): T[] {
  const target = index + delta;
  if (index < 0 || index >= items.length || target < 0 || target >= items.length) {
    return items;
  }
  const next = items.slice();
  const [moved] = next.splice(index, 1);
  next.splice(target, 0, moved);
  return next;
}

/**
 * Move an item from `fromIndex` to before or after `toIndex`, returning the
 * original array reference if the resulting position is unchanged.
 */
export function moveItemToTarget<T>(
  items: T[],
  fromIndex: number,
  toIndex: number,
  position: 'before' | 'after',
): T[] {
  if (
    fromIndex < 0 ||
    fromIndex >= items.length ||
    toIndex < 0 ||
    toIndex >= items.length ||
    fromIndex === toIndex
  ) {
    return items;
  }
  const next = items.slice();
  const [moved] = next.splice(fromIndex, 1);
  let insertIndex = position === 'before' ? toIndex : toIndex + 1;
  if (fromIndex < insertIndex) {
    insertIndex -= 1;
  }
  insertIndex = Math.max(0, Math.min(next.length, insertIndex));
  if (insertIndex === fromIndex) return items;
  next.splice(insertIndex, 0, moved);
  return next;
}

export interface DuplicateColumnInfo {
  name: string;
  count: number;
  positions: number[]; // 1-based column positions
}

/**
 * Find column names that appear more than once (case-insensitive, trimmed).
 * Workbook tables rely on unique field names for formulas, filters, pivots, and SQL refreshes.
 */
export function findDuplicateQueryColumns(columns: string[]): DuplicateColumnInfo[] {
  const groups = new Map<string, { displayName: string; positions: number[] }>();
  columns.forEach((raw, idx) => {
    const trimmed = (raw ?? '').trim();
    if (!trimmed) return;
    const key = trimmed.toLowerCase();
    const existing = groups.get(key);
    if (existing) {
      existing.positions.push(idx + 1);
    } else {
      groups.set(key, { displayName: trimmed, positions: [idx + 1] });
    }
  });
  const duplicates: DuplicateColumnInfo[] = [];
  for (const entry of groups.values()) {
    if (entry.positions.length > 1) {
      duplicates.push({
        name: entry.displayName,
        count: entry.positions.length,
        positions: entry.positions,
      });
    }
  }
  return duplicates;
}
