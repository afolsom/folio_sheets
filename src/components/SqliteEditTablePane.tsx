import { AlertTriangle, Check, Link2, Plus, Save, Table2, Trash2 } from 'lucide-react';
import React, { useEffect, useMemo, useState } from 'react';
import {
  SQLITE_COLUMN_TYPES,
  type SqliteColumnInfo,
  type SqliteColumnType,
  type SqliteForeignKeyRef,
  type SqliteSession,
  type SqliteTableInfo,
} from '../spreadsheet/sqliteClient';

interface SqliteEditTablePaneProps {
  session: SqliteSession;
  editableTables: SqliteTableInfo[];
  selectedTableName: string;
  isDirty: boolean;
  onSelectTableName: (name: string) => void;
  onSchemaChanged: () => Promise<void> | void;
  onTableRenamed: (oldName: string, newName: string) => void;
  onTableDeleted: (deletedName: string) => void;
}

interface ColumnDraft {
  name: string;
  type: string;
  notNull: boolean;
  defaultValue: string;
}

function draftFromColumn(col: SqliteColumnInfo): ColumnDraft {
  return {
    name: col.name,
    type: col.type || 'TEXT',
    notNull: col.notnull,
    defaultValue: col.defaultValue ?? '',
  };
}

function isColumnDirty(col: SqliteColumnInfo, draft: ColumnDraft | undefined): boolean {
  if (!draft) return false;
  return (
    draft.name.trim() !== col.name ||
    draft.type.trim() !== (col.type || 'TEXT') ||
    draft.notNull !== col.notnull ||
    draft.defaultValue !== (col.defaultValue ?? '')
  );
}

function mapRawToColumnType(rawType: string): SqliteColumnType {
  const upper = rawType.trim().toUpperCase();
  if (SQLITE_COLUMN_TYPES.includes(upper as SqliteColumnType)) {
    return upper as SqliteColumnType;
  }
  if (upper.includes('INT')) return 'INTEGER';
  if (upper.includes('REAL') || upper.includes('FLOA') || upper.includes('DOUB')) return 'REAL';
  if (upper.includes('NUM') || upper.includes('DEC') || upper.includes('BOOL')) return 'NUMERIC';
  if (upper.includes('BLOB')) return 'BLOB';
  return 'TEXT';
}

export const SqliteEditTablePane: React.FC<SqliteEditTablePaneProps> = ({
  session,
  editableTables,
  selectedTableName,
  isDirty,
  onSelectTableName,
  onSchemaChanged,
  onTableRenamed,
  onTableDeleted,
}) => {
  const table =
    editableTables.find((t) => t.name === selectedTableName) ?? editableTables[0] ?? null;

  const [renameDraft, setRenameDraft] = useState(table?.name ?? '');
  const [columnDrafts, setColumnDrafts] = useState<Record<string, ColumnDraft>>({});
  const [confirmDropCol, setConfirmDropCol] = useState<string | null>(null);
  const [confirmDropTable, setConfirmDropTable] = useState(false);

  // Add column inline form
  const [newColName, setNewColName] = useState('');
  const [newColType, setNewColType] = useState<SqliteColumnType>('TEXT');
  const [newColNotNull, setNewColNotNull] = useState(false);
  const [newColDefault, setNewColDefault] = useState('');
  const [newColRelational, setNewColRelational] = useState(false);
  const [newColRef, setNewColRef] = useState<SqliteForeignKeyRef | undefined>(undefined);

  const relationalTableOptions = useMemo(
    () =>
      editableTables
        .filter((t) => t.name !== table?.name && t.columns.length > 0)
        .map((t) => ({ tableName: t.name, columns: t.columns })),
    [editableTables, table?.name],
  );

  // Feedback banner
  const [error, setError] = useState<string | null>(null);
  const [success, setSuccess] = useState<string | null>(null);
  const [warnings, setWarnings] = useState<string[]>([]);

  // Full reset when switching to a different table
  useEffect(() => {
    setRenameDraft(table?.name ?? '');
    const nextDrafts: Record<string, ColumnDraft> = {};
    for (const col of table?.columns ?? []) {
      nextDrafts[col.name] = draftFromColumn(col);
    }
    setColumnDrafts(nextDrafts);
    setConfirmDropCol(null);
    setConfirmDropTable(false);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [table?.name]);

  // Keep columnDrafts synced with added/removed columns without clobbering unsaved edits on sibling columns
  useEffect(() => {
    if (!table) return;
    setColumnDrafts((prev) => {
      const next: Record<string, ColumnDraft> = {};
      for (const col of table.columns) {
        next[col.name] = prev[col.name] ?? draftFromColumn(col);
      }
      return next;
    });
  }, [table?.columns]);

  // Clear inline feedback when switching to a different table
  useEffect(() => {
    setError(null);
    setSuccess(null);
    setWarnings([]);
  }, [selectedTableName]);

  if (!table) {
    return (
      <div className="flex flex-1 items-center justify-center p-6 text-center text-xs text-slate-500">
        Create a table first to rename it, delete it, or edit its fields.
      </div>
    );
  }

  const clearFeedback = () => {
    setError(null);
    setSuccess(null);
    setWarnings([]);
  };

  const handleRenameSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    clearFeedback();
    const trimmed = renameDraft.trim();
    if (!trimmed) {
      setError('Enter a new table name.');
      return;
    }
    if (trimmed === table.name) return;
    try {
      const oldName = table.name;
      session.renameTable(oldName, trimmed);
      void onSchemaChanged();
      onTableRenamed(oldName, trimmed);
      setSuccess(`Renamed table "${oldName}" to "${trimmed}".`);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to rename table.');
    }
  };

  const handleSaveColumn = (col: SqliteColumnInfo) => {
    clearFeedback();
    const draft = columnDrafts[col.name];
    if (!draft) return;
    try {
      const res = session.updateColumn(table.name, col.name, {
        newName: draft.name,
        type: draft.type,
        notNull: draft.notNull,
        defaultValue: draft.defaultValue,
      });
      const trimmedNewName = draft.name.trim();
      setColumnDrafts((prev) => {
        const next = { ...prev };
        delete next[col.name];
        next[trimmedNewName] = {
          name: trimmedNewName,
          type: draft.type.trim() || col.type || 'TEXT',
          notNull: draft.notNull,
          defaultValue: draft.defaultValue,
        };
        return next;
      });
      void onSchemaChanged();
      setWarnings(res.warnings);
      const renamedNote =
        trimmedNewName !== col.name ? ` (renamed to "${trimmedNewName}")` : '';
      setSuccess(`Updated field "${col.name}"${renamedNote}.`);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to update field.');
    }
  };

  const handleDropColumn = (colName: string) => {
    clearFeedback();
    try {
      const res = session.dropColumn(table.name, colName);
      setConfirmDropCol(null);
      void onSchemaChanged();
      setWarnings(res.warnings);
      setSuccess(`Deleted field "${colName}" from "${table.name}".`);
    } catch (err) {
      setConfirmDropCol(null);
      setError(err instanceof Error ? err.message : 'Failed to delete field.');
    }
  };

  const handleAddColumn = (e: React.FormEvent) => {
    e.preventDefault();
    clearFeedback();
    const trimmed = newColName.trim();
    if (!trimmed) {
      setError('Enter a name for the new field.');
      return;
    }
    try {
      session.addColumn(table.name, {
        name: trimmed,
        type: newColType,
        notNull: newColNotNull,
        defaultValue: newColDefault,
        ...(newColRelational && newColRef ? { references: newColRef } : {}),
      });
      setNewColName('');
      setNewColType('TEXT');
      setNewColNotNull(false);
      setNewColDefault('');
      setNewColRelational(false);
      setNewColRef(undefined);
      void onSchemaChanged();
      const relNote =
        newColRelational && newColRef
          ? ` → ${newColRef.table}.${newColRef.column}`
          : '';
      setSuccess(`Added field "${trimmed}" (${newColType}${relNote}) to "${table.name}".`);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to add field.');
    }
  };

  const handleDropTable = () => {
    clearFeedback();
    try {
      const deletedName = table.name;
      session.dropTable(deletedName, 'table');
      setConfirmDropTable(false);
      void onSchemaChanged();
      onTableDeleted(deletedName);
    } catch (err) {
      setConfirmDropTable(false);
      setError(err instanceof Error ? err.message : 'Failed to delete table.');
    }
  };

  const renameDirty = renameDraft.trim() !== '' && renameDraft.trim() !== table.name;

  return (
    <div className="flex flex-1 flex-col min-h-0 overflow-hidden">
      <div className="flex-1 overflow-y-auto p-3 sm:p-4 space-y-4 grid-scroll">
        {/* Table Picker */}
        <div className="flex flex-wrap items-end justify-between gap-3">
          <div className="min-w-[200px] flex-1 max-w-xs">
            <label
              htmlFor="sqlite-edit-table-select"
              className="block text-xs font-semibold text-slate-700 mb-1"
            >
              Editing table
            </label>
            <select
              id="sqlite-edit-table-select"
              value={table.name}
              onChange={(e) => onSelectTableName(e.target.value)}
              className="w-full h-9 rounded-lg border border-slate-300 bg-white px-2.5 text-base sm:text-xs font-medium text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-2 focus:ring-[#0D6E52]/20"
            >
              {editableTables.map((t) => (
                <option key={t.name} value={t.name}>
                  {t.name}
                  {t.rowCount !== null ? ` (${t.rowCount.toLocaleString()} rows)` : ''}
                </option>
              ))}
            </select>
          </div>
          <span className="text-[11px] text-slate-500 pb-2 tabular-nums">
            {table.columns.length} {table.columns.length === 1 ? 'field' : 'fields'}
            {table.rowCount !== null ? ` · ${table.rowCount.toLocaleString()} rows` : ''}
          </span>
        </div>

        {/* Feedback Banners */}
        {success && (
          <div className="flex items-start gap-2 rounded-lg border border-emerald-200 bg-[#ECFDF5] px-3 py-2 text-xs text-[#065F46]">
            <Check className="h-4 w-4 shrink-0 text-[#0D6E52] mt-0.5" />
            <span className="font-medium">{success}</span>
          </div>
        )}
        {warnings.length > 0 && (
          <div className="rounded-lg border border-amber-200 bg-amber-50 px-3 py-2 text-xs text-amber-800 space-y-1">
            {warnings.map((w, i) => (
              <div key={i} className="flex items-start gap-2">
                <AlertTriangle className="h-3.5 w-3.5 shrink-0 mt-0.5" />
                <span>{w}</span>
              </div>
            ))}
          </div>
        )}
        {error && (
          <div className="flex items-start gap-2 rounded-lg border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-700">
            <AlertTriangle className="h-4 w-4 shrink-0 mt-0.5" />
            <span>{error}</span>
          </div>
        )}

        {/* Rename Table Section */}
        <form
          onSubmit={handleRenameSubmit}
          className="rounded-lg border border-slate-200 bg-slate-50/60 p-3 space-y-2"
        >
          <label
            htmlFor="sqlite-rename-table-input"
            className="block text-xs font-semibold text-slate-800"
          >
            Table name
          </label>
          <div className="flex flex-wrap sm:flex-nowrap items-center gap-2">
            <input
              id="sqlite-rename-table-input"
              type="text"
              value={renameDraft}
              onChange={(e) => {
                setRenameDraft(e.target.value);
                if (error) setError(null);
              }}
              placeholder="Table name"
              className="flex-1 min-w-[180px] h-9 rounded-lg border border-slate-300 bg-white px-3 font-mono text-base sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-2 focus:ring-[#0D6E52]/20"
            />
            <button
              type="submit"
              disabled={!renameDirty}
              className="inline-flex h-9 items-center gap-1.5 rounded-lg bg-[#0D6E52] px-3.5 text-xs font-semibold text-white hover:bg-[#0A5842] disabled:opacity-40 disabled:cursor-not-allowed whitespace-nowrap cursor-pointer"
            >
              <Save className="h-3.5 w-3.5" />
              Rename table
            </button>
          </div>
        </form>

        {/* Existing Fields Editor */}
        <div className="space-y-2">
          <div className="flex items-center justify-between gap-2">
            <h3 className="text-xs font-semibold text-slate-800">Data fields</h3>
            <span className="text-[11px] text-slate-500">
              Change name, data type, default, or delete a field
            </span>
          </div>

          <div className="space-y-2">
            {table.columns.map((col) => {
              const draft = columnDrafts[col.name] ?? draftFromColumn(col);
              const dirty = isColumnDirty(col, draft);
              const isConfirmingDrop = confirmDropCol === col.name;
              const isStandardType = SQLITE_COLUMN_TYPES.includes(
                draft.type.toUpperCase() as SqliteColumnType,
              );
              const typeSelectValue = isStandardType ? draft.type.toUpperCase() : draft.type;
              const typeOptions = isStandardType
                ? [...SQLITE_COLUMN_TYPES]
                : [draft.type, ...SQLITE_COLUMN_TYPES];

              return (
                <div
                  key={col.name}
                  className={`rounded-lg border p-2.5 space-y-2 transition-colors ${
                    dirty
                      ? 'border-[#0D6E52] bg-[#ECFDF5]/40'
                      : 'border-slate-200 bg-white'
                  }`}
                >
                  <div className="flex flex-wrap sm:flex-nowrap items-center gap-2">
                    <input
                      type="text"
                      value={draft.name}
                      onChange={(e) =>
                        setColumnDrafts((prev) => ({
                          ...prev,
                          [col.name]: { ...draft, name: e.target.value },
                        }))
                      }
                      aria-label={`Field name for ${col.name}`}
                      className="flex-1 min-w-[120px] h-8 rounded-md border border-slate-300 bg-white px-2.5 font-mono text-base sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
                    />
                    <select
                      value={typeSelectValue}
                      onChange={(e) =>
                        setColumnDrafts((prev) => ({
                          ...prev,
                          [col.name]: { ...draft, type: e.target.value },
                        }))
                      }
                      aria-label={`Data type for ${col.name}`}
                      className="h-8 rounded-md border border-slate-300 bg-white px-2 font-mono text-base sm:text-xs text-slate-800 focus:border-[#0D6E52] focus:outline-none"
                    >
                      {typeOptions.map((t) => (
                        <option key={t} value={t}>
                          {t}
                        </option>
                      ))}
                    </select>
                    <input
                      type="text"
                      value={draft.defaultValue}
                      onChange={(e) =>
                        setColumnDrafts((prev) => ({
                          ...prev,
                          [col.name]: { ...draft, defaultValue: e.target.value },
                        }))
                      }
                      placeholder="Default"
                      aria-label={`Default value for ${col.name}`}
                      className="w-full sm:w-28 h-8 rounded-md border border-slate-300 bg-white px-2 text-base sm:text-xs text-slate-800 placeholder:text-slate-400 focus:border-[#0D6E52] focus:outline-none"
                    />
                    <button
                      type="button"
                      disabled={!dirty}
                      onClick={() => handleSaveColumn(col)}
                      className={`inline-flex h-8 items-center gap-1 rounded-md px-2.5 text-xs font-semibold whitespace-nowrap transition-colors ${
                        dirty
                          ? 'bg-[#0D6E52] text-white hover:bg-[#0A5842] cursor-pointer'
                          : 'border border-slate-200 bg-slate-50 text-slate-400 cursor-not-allowed'
                      }`}
                      title={dirty ? `Save changes to ${col.name}` : 'No unsaved changes'}
                    >
                      <Save className="h-3 w-3" />
                      Save
                    </button>

                    {isConfirmingDrop ? (
                      <div className="inline-flex h-8 items-center gap-1.5 rounded-md border border-red-200 bg-red-50 px-2 text-[11px] shrink-0">
                        <button
                          type="button"
                          onClick={() => handleDropColumn(col.name)}
                          className="font-semibold text-red-700 hover:underline cursor-pointer"
                        >
                          Delete
                        </button>
                        <button
                          type="button"
                          onClick={() => setConfirmDropCol(null)}
                          className="text-slate-500 hover:text-slate-800 cursor-pointer"
                        >
                          Cancel
                        </button>
                      </div>
                    ) : (
                      <button
                        type="button"
                        disabled={table.columns.length <= 1}
                        onClick={() => setConfirmDropCol(col.name)}
                        className="inline-flex h-8 w-8 shrink-0 items-center justify-center rounded-md text-slate-400 hover:bg-red-50 hover:text-red-600 disabled:opacity-30 disabled:pointer-events-none cursor-pointer"
                        title={
                          table.columns.length <= 1
                            ? 'A table must keep at least one field'
                            : `Delete field "${col.name}"`
                        }
                        aria-label={`Delete field ${col.name}`}
                      >
                        <Trash2 className="h-3.5 w-3.5" />
                      </button>
                    )}
                  </div>

                  <div className="flex flex-wrap items-center gap-3 text-[11px] text-slate-600">
                    <label className="inline-flex items-center gap-1.5 cursor-pointer select-none">
                      <input
                        type="checkbox"
                        checked={draft.notNull}
                        onChange={(e) =>
                          setColumnDrafts((prev) => ({
                            ...prev,
                            [col.name]: { ...draft, notNull: e.target.checked },
                          }))
                        }
                        className="h-3.5 w-3.5 rounded border-slate-300 accent-[#0D6E52]"
                      />
                      Not null
                    </label>
                    {col.pk && (
                      <span className="rounded bg-[#ECFDF5] px-1.5 py-0.5 font-mono text-[10px] font-semibold text-[#065F46]">
                        PRIMARY KEY{col.autoIncrement ? ' · AUTOINCREMENT' : ''}
                      </span>
                    )}
                    {col.references && (
                      <span
                        className="inline-flex items-center gap-1 rounded bg-[#ECFDF5] px-1.5 py-0.5 font-mono text-[10px] font-medium text-[#065F46]"
                        title={`Foreign key referencing ${col.references.table}.${col.references.column}`}
                      >
                        <Link2 className="h-2.5 w-2.5" />
                        {col.references.table}.{col.references.column}
                      </span>
                    )}
                    {dirty && (
                      <button
                        type="button"
                        onClick={() =>
                          setColumnDrafts((prev) => ({
                            ...prev,
                            [col.name]: draftFromColumn(col),
                          }))
                        }
                        className="ml-auto text-[11px] font-medium text-slate-500 hover:text-slate-800 hover:underline cursor-pointer"
                      >
                        Revert
                      </button>
                    )}
                  </div>
                </div>
              );
            })}
          </div>
        </div>

        {/* Add New Field Section */}
        <form
          onSubmit={handleAddColumn}
          className="rounded-lg border border-dashed border-slate-300 bg-slate-50/70 p-3 space-y-2.5"
        >
          <div className="flex items-center gap-1.5 text-xs font-semibold text-slate-800">
            <Plus className="h-3.5 w-3.5 text-[#0D6E52]" />
            Add new field
          </div>
          <div className="flex flex-wrap sm:flex-nowrap items-center gap-2">
            <input
              type="text"
              value={newColName}
              onChange={(e) => setNewColName(e.target.value)}
              placeholder="field_name"
              aria-label="New field name"
              className="flex-1 min-w-[130px] h-8 rounded-md border border-slate-300 bg-white px-2.5 font-mono text-base sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
            />
            <select
              value={newColType}
              onChange={(e) => setNewColType(e.target.value as SqliteColumnType)}
              aria-label="New field data type"
              className="h-8 rounded-md border border-slate-300 bg-white px-2 font-mono text-base sm:text-xs text-slate-800 focus:border-[#0D6E52] focus:outline-none"
            >
              {SQLITE_COLUMN_TYPES.map((t) => (
                <option key={t} value={t}>
                  {t}
                </option>
              ))}
            </select>
            <input
              type="text"
              value={newColDefault}
              onChange={(e) => setNewColDefault(e.target.value)}
              placeholder="Default (optional)"
              aria-label="New field default value"
              className="w-full sm:w-32 h-8 rounded-md border border-slate-300 bg-white px-2 text-base sm:text-xs text-slate-800 placeholder:text-slate-400 focus:border-[#0D6E52] focus:outline-none"
            />
            <button
              type="submit"
              disabled={!newColName.trim()}
              className="inline-flex h-8 items-center gap-1 rounded-md bg-[#0D6E52] px-3 text-xs font-semibold text-white hover:bg-[#0A5842] disabled:opacity-40 disabled:cursor-not-allowed whitespace-nowrap cursor-pointer"
            >
              <Plus className="h-3.5 w-3.5" />
              Add field
            </button>
          </div>
          <div className="flex flex-wrap items-center gap-x-4 gap-y-2">
            <label className="inline-flex items-center gap-1.5 text-[11px] text-slate-600 cursor-pointer select-none">
              <input
                type="checkbox"
                checked={newColNotNull}
                onChange={(e) => setNewColNotNull(e.target.checked)}
                className="h-3.5 w-3.5 rounded border-slate-300 accent-[#0D6E52]"
              />
              Not null
            </label>
            <label
              className={`inline-flex items-center gap-1.5 text-[11px] select-none ${
                relationalTableOptions.length > 0
                  ? 'text-slate-700 cursor-pointer'
                  : 'text-slate-400 opacity-55 cursor-not-allowed'
              }`}
              title={
                relationalTableOptions.length > 0
                  ? 'Link this field to a field in another table'
                  : 'Create another table first to link relational fields'
              }
            >
              <input
                type="checkbox"
                checked={newColRelational}
                disabled={relationalTableOptions.length === 0}
                onChange={(e) => {
                  const checked = e.target.checked;
                  setNewColRelational(checked);
                  if (!checked) {
                    setNewColRef(undefined);
                  } else if (relationalTableOptions.length > 0) {
                    const firstTbl = relationalTableOptions[0];
                    const firstCol = firstTbl.columns[0];
                    if (firstCol) {
                      setNewColRef({ table: firstTbl.tableName, column: firstCol.name });
                      setNewColName(firstCol.name);
                      setNewColType(mapRawToColumnType(firstCol.type));
                    }
                  }
                }}
                className="h-3.5 w-3.5 rounded border-slate-300 accent-[#0D6E52]"
              />
              <Link2 className="h-3 w-3 text-[#0D6E52]" />
              Relational
            </label>
            {newColRelational && relationalTableOptions.length > 0 && (
              <select
                value={newColRef ? `${newColRef.table}::${newColRef.column}` : ''}
                onChange={(e) => {
                  const [refTbl, refCol] = e.target.value.split('::');
                  const tbl = relationalTableOptions.find((t) => t.tableName === refTbl);
                  const col = tbl?.columns.find((c) => c.name === refCol);
                  if (tbl && col) {
                    setNewColRef({ table: tbl.tableName, column: col.name });
                    setNewColName(col.name);
                    setNewColType(mapRawToColumnType(col.type));
                  }
                }}
                aria-label="Pick related field across database"
                className="h-7 rounded-md border border-[#0D6E52]/50 bg-[#ECFDF5] px-2 font-mono text-[11px] font-medium text-[#065F46] focus:border-[#0D6E52] focus:outline-none"
              >
                {relationalTableOptions.map((grp) => (
                  <optgroup key={grp.tableName} label={grp.tableName}>
                    {grp.columns.map((c) => (
                      <option
                        key={`${grp.tableName}::${c.name}`}
                        value={`${grp.tableName}::${c.name}`}
                      >
                        {grp.tableName}.{c.name} ({c.type})
                      </option>
                    ))}
                  </optgroup>
                ))}
              </select>
            )}
          </div>
        </form>

        {/* Danger Zone: Delete Table */}
        <div className="rounded-lg border border-red-200 bg-red-50/50 p-3 flex flex-wrap items-center justify-between gap-3">
          <div className="min-w-0">
            <div className="flex items-center gap-1.5 text-xs font-semibold text-red-700">
              <Table2 className="h-3.5 w-3.5 shrink-0" />
              Delete table
            </div>
            <p className="text-[11px] text-red-600/90 mt-0.5">
              Permanently removes &ldquo;{table.name}&rdquo;
              {table.rowCount !== null
                ? ` and all ${table.rowCount.toLocaleString()} ${table.rowCount === 1 ? 'row' : 'rows'}`
                : ''}{' '}
              from this database.
            </p>
          </div>

          {confirmDropTable ? (
            <div className="flex items-center gap-2 shrink-0">
              <button
                type="button"
                onClick={handleDropTable}
                className="rounded-lg bg-red-600 px-3 py-1.5 text-xs font-semibold text-white hover:bg-red-700 cursor-pointer whitespace-nowrap"
              >
                Delete permanently
              </button>
              <button
                type="button"
                onClick={() => setConfirmDropTable(false)}
                className="rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
              >
                Cancel
              </button>
            </div>
          ) : (
            <button
              type="button"
              onClick={() => setConfirmDropTable(true)}
              className="inline-flex items-center gap-1.5 rounded-lg border border-red-300 bg-white px-3 py-1.5 text-xs font-semibold text-red-700 hover:bg-red-50 cursor-pointer shrink-0"
            >
              <Trash2 className="h-3.5 w-3.5" />
              Delete table
            </button>
          )}
        </div>
      </div>

      {/* Footer note */}
      <div className="flex items-center justify-between gap-2 border-t border-slate-200 bg-slate-50 px-3 sm:px-4 py-2 text-[11px] text-slate-500 shrink-0">
        <span>
          Schema changes preserve existing rows inside a safe SQLite transaction.
        </span>
        {!session.sourcePath && isDirty && (
          <span className="hidden sm:inline font-medium text-[#0D6E52]">
            Download .db to save changes
          </span>
        )}
      </div>
    </div>
  );
};
