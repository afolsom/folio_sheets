import type { Database, SqlJsStatic } from 'sql.js';

export const SQLITE_COLUMN_TYPES = ['INTEGER', 'TEXT', 'REAL', 'NUMERIC', 'BLOB'] as const;
export type SqliteColumnType = (typeof SQLITE_COLUMN_TYPES)[number];

export interface SqliteColumnInfo {
  name: string;
  type: string;
  notnull: boolean;
  pk: boolean;
  defaultValue: string | null;
  autoIncrement: boolean;
}

export interface NewColumnDef {
  name: string;
  type: SqliteColumnType;
  primaryKey: boolean;
  autoIncrement: boolean;
  notNull: boolean;
  defaultValue: string;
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
    .replace(/'(?:''|[^'])*'/g, "''");
}

function detectMutationSql(sql: string): boolean {
  const cleaned = stripSqlCommentsAndStrings(sql);
  if (
    /\b(create|alter|drop|insert|update|delete|replace|vacuum|attach|detach|reindex|analyze)\b/i.test(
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
    const master = this.db.exec(
      "SELECT name, type, sql FROM sqlite_master WHERE type IN ('table', 'view') AND name NOT LIKE 'sqlite_%' ORDER BY type, name COLLATE NOCASE;",
    );
    if (master.length === 0) return [];

    return master[0].values.map((row) => {
      const name = String(row[0]);
      const type = String(row[1]) === 'view' ? 'view' : 'table';
      const createSql = String(row[2] || '');
      const hasAutoIncKeyword = /\bautoincrement\b/i.test(createSql);

      let rowCount: number | null = null;
      try {
        const countRes = this.db.exec(`SELECT COUNT(*) FROM ${escapeIdent(name)};`);
        if (countRes.length > 0 && countRes[0].values.length > 0) {
          rowCount = Number(countRes[0].values[0][0]);
        }
      } catch {
        rowCount = null;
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

      const columns: SqliteColumnInfo[] = rawColumns.map((col) => {
        const isIntPk = pkCount === 1 && col.pk && col.type.trim().toUpperCase() === 'INTEGER';
        return {
          ...col,
          autoIncrement: isIntPk || (hasAutoIncKeyword && col.pk && col.type.trim().toUpperCase().includes('INT')),
        };
      });

      return { name, type, rowCount, columns };
    });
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
    const tableInfo = this.listTables().find((t) => t.name === tableName && t.type === 'table');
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

  close(): void {
    try {
      this.db.close();
    } catch {
      // Ignore double-close
    }
  }
}

export function inferSheetNameFromSql(sql: string, fallback = 'SQL Query'): string {
  const match = sql.match(/\bfrom\s+(?:"([^"]+)"|`([^`]+)`|\[([^\]]+)\]|([A-Za-z_][A-Za-z0-9_]*))/i);
  const raw = match ? (match[1] || match[2] || match[3] || match[4]) : '';
  const clean = raw.trim().slice(0, 32);
  return clean || fallback;
}
