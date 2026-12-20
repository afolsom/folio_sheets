import initSqlJs, { type Database, type SqlJsStatic } from 'sql.js';

export interface SqliteColumnInfo {
  name: string;
  type: string;
  notnull: boolean;
  pk: boolean;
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
}

let sqlPromise: Promise<SqlJsStatic> | null = null;

async function getSqlEngine(): Promise<SqlJsStatic> {
  if (!sqlPromise) {
    sqlPromise = initSqlJs({
      locateFile: () => './sql-wasm.wasm',
    }).catch((err) => {
      sqlPromise = null;
      throw err;
    });
  }
  return sqlPromise;
}

function escapeIdent(name: string): string {
  return `"${name.replace(/"/g, '""')}"`;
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
  public readonly byteSize: number;
  private db: Database;

  private constructor(
    db: Database,
    fileName: string,
    byteSize: number,
    sourcePath: string | null,
  ) {
    this.db = db;
    this.fileName = fileName;
    this.byteSize = byteSize;
    this.sourcePath = sourcePath;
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

  listTables(): SqliteTableInfo[] {
    const master = this.db.exec(
      "SELECT name, type FROM sqlite_master WHERE type IN ('table', 'view') AND name NOT LIKE 'sqlite_%' ORDER BY type, name COLLATE NOCASE;",
    );
    if (master.length === 0) return [];

    return master[0].values.map((row) => {
      const name = String(row[0]);
      const type = String(row[1]) === 'view' ? 'view' : 'table';

      let rowCount: number | null = null;
      try {
        const countRes = this.db.exec(`SELECT COUNT(*) FROM ${escapeIdent(name)};`);
        if (countRes.length > 0 && countRes[0].values.length > 0) {
          rowCount = Number(countRes[0].values[0][0]);
        }
      } catch {
        rowCount = null;
      }

      const columns: SqliteColumnInfo[] = [];
      try {
        const infoRes = this.db.exec(`PRAGMA table_info(${escapeIdent(name)});`);
        if (infoRes.length > 0) {
          for (const colRow of infoRes[0].values) {
            columns.push({
              name: String(colRow[1]),
              type: String(colRow[2] || 'ANY'),
              notnull: Number(colRow[3]) === 1,
              pk: Number(colRow[5]) > 0,
            });
          }
        }
      } catch {
        // Leave columns empty if pragma fails on a virtual table
      }

      return { name, type, rowCount, columns };
    });
  }

  runQuery(sql: string): SqliteQueryResult {
    const trimmed = sql.trim();
    if (!trimmed) {
      throw new Error('Enter a SQL query to run.');
    }

    const start = performance.now();
    const results = this.db.exec(trimmed);
    const elapsedMs = Math.round((performance.now() - start) * 10) / 10;

    if (results.length === 0) {
      return {
        columns: [],
        rows: [],
        rowCount: 0,
        elapsedMs,
        statementNote: 'Query ran with no result rows returned.',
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
