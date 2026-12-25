import {
  AlertCircle,
  Check,
  CheckCircle2,
  Database,
  Plus,
  Table2,
  X,
} from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import { isTemporalFormat } from '../spreadsheet/dateFunctions';
import {
  cellKey,
  evaluateSheetWithSpills,
  formatDisplayValue,
  isErrorValue,
} from '../spreadsheet/formulaEngine';
import {
  type NewColumnDef,
  SQLITE_COLUMN_TYPES,
  type SqliteColumnType,
  SqliteSession,
  type SqliteTableInfo,
  coerceValueForSqlite,
  inferSqliteColumnType,
  sanitizeSqlIdentifier,
} from '../spreadsheet/sqliteClient';
import {
  formatRangeA1,
  getTableColumnFields,
  getTableDataBounds,
  parseA1RangeInput,
} from '../spreadsheet/tableUtils';
import type {
  EvalValue,
  NormalizedRange,
  SheetData,
  SheetTable,
  StorageBackend,
  WorkbookData,
  WorkspaceEntry,
} from '../spreadsheet/types';
import {
  baseNameOf,
  createWorkspaceSqliteFile,
  readWorkspaceFileBinary,
  writeWorkspaceFileBinary,
} from '../storage/fileSystem';

export type SendToSqliteMode = 'create-table' | 'insert-rows';

export interface SendToSqliteModalProps {
  open: boolean;
  workbook: WorkbookData;
  activeSheet: SheetData;
  selection: NormalizedRange;
  initialMode?: SendToSqliteMode;
  initialSourceKind?: 'table' | 'range';
  initialTableId?: string | null;
  initialRange?: NormalizedRange | null;
  initialTableSelectionOnly?: boolean;
  activeSqliteSession: SqliteSession | null;
  workspaceDbFiles: WorkspaceEntry[];
  backend: StorageBackend;
  localRoot: FileSystemDirectoryHandle | null;
  workspaceLabel: string;
  onClose: () => void;
  onDbUpdated: (opts: {
    sourcePath: string | null;
    fileName: string;
    tableName: string;
    mode: SendToSqliteMode;
    insertedCount: number;
    openInExplorer: boolean;
  }) => Promise<void> | void;
}

interface SourceColumn {
  index: number;
  header: string;
  col: number;
  inferredType: SqliteColumnType;
}

interface CreateColumnConfig {
  sourceIndex: number;
  sourceHeader: string;
  include: boolean;
  name: string;
  type: SqliteColumnType;
  primaryKey: boolean;
  notNull: boolean;
}

const CREATE_NEW_DB_VALUE = '__create_new_db__';
const ACTIVE_SESSION_VALUE = '__active_session__';
const SKIP_COLUMN_VALUE = '__skip__';

function normalizeMatchKey(raw: string): string {
  return raw.toLowerCase().replace(/[^a-z0-9]/g, '');
}

function deduplicateNames(rawNames: string[]): string[] {
  const seen = new Map<string, number>();
  return rawNames.map((raw) => {
    const base = sanitizeSqlIdentifier(raw, 'col');
    const lower = base.toLowerCase();
    const count = seen.get(lower) ?? 0;
    seen.set(lower, count + 1);
    return count === 0 ? base : `${base}_${count + 1}`;
  });
}

function colIndexToLetter(col: number): string {
  let result = '';
  let n = col;
  while (n >= 0) {
    result = String.fromCharCode((n % 26) + 65) + result;
    n = Math.floor(n / 26) - 1;
  }
  return result;
}

export const SendToSqliteModal: React.FC<SendToSqliteModalProps> = ({
  open,
  workbook,
  activeSheet,
  selection,
  initialMode = 'create-table',
  initialSourceKind,
  initialTableId = null,
  initialRange = null,
  initialTableSelectionOnly = false,
  activeSqliteSession,
  workspaceDbFiles,
  backend,
  localRoot,
  workspaceLabel,
  onClose,
  onDbUpdated,
}) => {
  const allTables = useMemo(() => {
    const out: Array<{ sheet: SheetData; table: SheetTable }> = [];
    for (const s of workbook.sheets) {
      for (const t of s.tables ?? []) {
        out.push({ sheet: s, table: t });
      }
    }
    return out;
  }, [workbook.sheets]);

  const [mode, setMode] = useState<SendToSqliteMode>(initialMode);
  const [sourceKind, setSourceKind] = useState<'table' | 'range'>('range');
  const [selectedTableId, setSelectedTableId] = useState<string>('');
  const [tableScope, setTableScope] = useState<'all' | 'selected'>('all');
  const [rangeSheetId, setRangeSheetId] = useState<string>(activeSheet.id);
  const [rangeInput, setRangeInput] = useState<string>('');
  const [rangeHasHeaders, setRangeHasHeaders] = useState(true);

  const [dbSelection, setDbSelection] = useState<string>('');
  const [newDbName, setNewDbName] = useState<string>('');
  const [targetTables, setTargetTables] = useState<SqliteTableInfo[]>([]);
  const [loadingDb, setLoadingDb] = useState(false);
  const [dbLoadError, setDbLoadError] = useState<string | null>(null);

  // Create-table mode state
  const [newTableName, setNewTableName] = useState('');
  const [addAutoId, setAddAutoId] = useState(true);
  const [createCols, setCreateCols] = useState<CreateColumnConfig[]>([]);

  // Insert-rows mode state
  const [existingTableName, setExistingTableName] = useState('');
  const [columnMappings, setColumnMappings] = useState<Record<string, string>>({});

  // Shared options
  const [emptyAsNull, setEmptyAsNull] = useState(true);
  const [skipEmptyRows, setSkipEmptyRows] = useState(true);
  const [useFormattedDates, setUseFormattedDates] = useState(true);

  const [submitting, setSubmitting] = useState(false);
  const [submitError, setSubmitError] = useState<string | null>(null);
  const [completed, setCompleted] = useState<{
    fileName: string;
    sourcePath: string | null;
    tableName: string;
    inserted: number;
    mode: SendToSqliteMode;
  } | null>(null);

  // Track a temporary session only when previewing schemas of a non-active DB file
  const previewDbRef = useRef<{ key: string; session: SqliteSession } | null>(null);

  const disposePreviewSession = () => {
    if (previewDbRef.current) {
      previewDbRef.current.session.close();
      previewDbRef.current = null;
    }
  };

  useEffect(() => {
    return () => {
      disposePreviewSession();
    };
  }, []);

  // Reset modal state on open
  useEffect(() => {
    if (!open) return;

    setCompleted(null);
    setSubmitError(null);
    setDbLoadError(null);
    setSubmitting(false);

    const matchedInitialTable = initialTableId
      ? allTables.find((e) => e.table.id === initialTableId) ?? null
      : null;

    const resolvedSourceKind: 'table' | 'range' =
      initialSourceKind ?? (matchedInitialTable ? 'table' : 'range');

    setSourceKind(resolvedSourceKind);
    setSelectedTableId(
      matchedInitialTable?.table.id ?? allTables[0]?.table.id ?? '',
    );
    setTableScope(
      resolvedSourceKind === 'table' && initialTableSelectionOnly ? 'selected' : 'all',
    );
    setRangeSheetId(activeSheet.id);
    setRangeInput(formatRangeA1(initialRange ?? selection));
    setRangeHasHeaders(true);
    setMode(initialMode);
    setEmptyAsNull(true);
    setSkipEmptyRows(true);
    setUseFormattedDates(true);
    setAddAutoId(true);

    // Default target DB: active connected session > first workspace DB > create new DB
    if (activeSqliteSession) {
      setDbSelection(
        activeSqliteSession.sourcePath
          ? activeSqliteSession.sourcePath
          : ACTIVE_SESSION_VALUE,
      );
    } else if (workspaceDbFiles.length > 0) {
      setDbSelection(workspaceDbFiles[0].path);
    } else {
      setDbSelection(CREATE_NEW_DB_VALUE);
    }
    setNewDbName(`${sanitizeSqlIdentifier(activeSheet.name, 'workbook_data')}.db`);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [open, initialMode, initialSourceKind, initialTableId, initialTableSelectionOnly]);

  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && !submitting) {
        e.stopPropagation();
        onClose();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [open, submitting, onClose]);

  // If user switches to "Insert rows" while "Create new DB" is selected, nudge to an existing DB if available
  const hasExistingDb = Boolean(activeSqliteSession || workspaceDbFiles.length > 0);
  const canCreateNewDbMode = dbSelection === CREATE_NEW_DB_VALUE;

  // Load schema of selected target DB when dbSelection changes
  useEffect(() => {
    if (!open) return;
    if (dbSelection === CREATE_NEW_DB_VALUE) {
      setTargetTables([]);
      setExistingTableName('');
      setDbLoadError(null);
      setLoadingDb(false);
      if (mode === 'insert-rows') setMode('create-table');
      return;
    }

    const isSameAsActive =
      (dbSelection === ACTIVE_SESSION_VALUE && activeSqliteSession) ||
      (activeSqliteSession && activeSqliteSession.sourcePath === dbSelection);

    if (isSameAsActive && activeSqliteSession) {
      setLoadingDb(false);
      setDbLoadError(null);
      const list = activeSqliteSession.listTables().filter((t) => t.type === 'table');
      setTargetTables(list);
      setExistingTableName((prev) =>
        list.some((t) => t.name === prev) ? prev : list[0]?.name ?? '',
      );
      return;
    }

    let cancelled = false;
    setLoadingDb(true);
    setDbLoadError(null);
    setTargetTables([]);

    (async () => {
      try {
        const bytes = await readWorkspaceFileBinary(backend, localRoot, dbSelection);
        if (cancelled) return;
        const fileName = baseNameOf(dbSelection);
        const session = await SqliteSession.open(bytes, fileName, dbSelection);
        if (cancelled) {
          session.close();
          return;
        }
        disposePreviewSession();
        previewDbRef.current = { key: dbSelection, session };
        const list = session.listTables().filter((t) => t.type === 'table');
        setTargetTables(list);
        setExistingTableName((prev) =>
          list.some((t) => t.name === prev) ? prev : list[0]?.name ?? '',
        );
      } catch (err) {
        if (!cancelled) {
          setDbLoadError(
            err instanceof Error ? err.message : 'Could not inspect this SQLite database.',
          );
        }
      } finally {
        if (!cancelled) setLoadingDb(false);
      }
    })();

    return () => {
      cancelled = true;
    };
  }, [open, dbSelection, activeSqliteSession, backend, localRoot, mode]);

  // Evaluate source sheet and extract headers + typed rows
  const sourceSheet: SheetData | null = useMemo(() => {
    if (sourceKind === 'table') {
      return allTables.find((e) => e.table.id === selectedTableId)?.sheet ?? activeSheet;
    }
    return workbook.sheets.find((s) => s.id === rangeSheetId) ?? activeSheet;
  }, [sourceKind, allTables, selectedTableId, workbook.sheets, rangeSheetId, activeSheet]);

  const sourceEvaluated: Record<string, EvalValue> = useMemo(() => {
    if (!open || !sourceSheet) return {};
    return evaluateSheetWithSpills(sourceSheet, workbook).values;
  }, [open, sourceSheet, workbook]);

  const selectedTableEntry = useMemo(
    () => (sourceKind === 'table' ? allTables.find((e) => e.table.id === selectedTableId) ?? null : null),
    [sourceKind, allTables, selectedTableId],
  );

  // Intersection of the active sheet's selection with the selected structured table's data bounds
  const selectedTableMeta = useMemo(() => {
    if (!selectedTableEntry) return null;
    const { table, sheet } = selectedTableEntry;
    const bounds = getTableDataBounds(table);
    const totalRows = bounds.hasDataRows ? bounds.maxRow - bounds.minRow + 1 : 0;
    const totalCols = bounds.maxCol - bounds.minCol + 1;
    if (sheet.id !== activeSheet.id || !bounds.hasDataRows) {
      return {
        bounds,
        totalRows,
        totalCols,
        intersection: null as NormalizedRange | null,
        isStrictSubset: false,
      };
    }
    const minRow = Math.max(selection.minRow, bounds.minRow);
    const maxRow = Math.min(selection.maxRow, bounds.maxRow);
    const minCol = Math.max(selection.minCol, bounds.minCol);
    const maxCol = Math.min(selection.maxCol, bounds.maxCol);
    if (minRow > maxRow || minCol > maxCol) {
      return {
        bounds,
        totalRows,
        totalCols,
        intersection: null as NormalizedRange | null,
        isStrictSubset: false,
      };
    }
    const intersection: NormalizedRange = { minRow, maxRow, minCol, maxCol };
    const isStrictSubset =
      minRow > bounds.minRow ||
      maxRow < bounds.maxRow ||
      minCol > bounds.minCol ||
      maxCol < bounds.maxCol;
    return { bounds, totalRows, totalCols, intersection, isStrictSubset };
  }, [selectedTableEntry, activeSheet.id, selection]);

  const effectiveTableScope: 'all' | 'selected' =
    tableScope === 'selected' && selectedTableMeta?.intersection ? 'selected' : 'all';

  const extracted = useMemo(() => {
    if (!sourceSheet) {
      return {
        ok: false as const,
        error: 'No source worksheet available.',
      };
    }

    let columns: SourceColumn[] = [];
    let dataRowIndices: number[] = [];
    let label = '';
    let suggestedTableName = sanitizeSqlIdentifier(sourceSheet.name, 'sheet_data');
    let colIndices: number[] = [];

    if (sourceKind === 'table') {
      const entry = selectedTableEntry;
      if (!entry || !selectedTableMeta) {
        return {
          ok: false as const,
          error: 'Select a workbook table first, or switch to Cell Range.',
        };
      }
      const { table, sheet } = entry;
      const allFields = getTableColumnFields(table, sheet, sourceEvaluated);
      const activeBounds =
        effectiveTableScope === 'selected' && selectedTableMeta.intersection
          ? selectedTableMeta.intersection
          : selectedTableMeta.bounds;
      const hasRows =
        effectiveTableScope === 'selected' && selectedTableMeta.intersection
          ? true
          : selectedTableMeta.bounds.hasDataRows;
      const fields = allFields.filter(
        (f) => f.col >= activeBounds.minCol && f.col <= activeBounds.maxCol,
      );
      colIndices = fields.map((f) => f.col);
      if (hasRows) {
        for (let r = activeBounds.minRow; r <= activeBounds.maxRow; r++) {
          dataRowIndices.push(r);
        }
      }
      label =
        effectiveTableScope === 'selected' && selectedTableMeta.intersection
          ? `${sheet.name} · ${table.name} (${formatRangeA1(selectedTableMeta.intersection)})`
          : `${sheet.name} · ${table.name}`;
      suggestedTableName = sanitizeSqlIdentifier(table.name, 'table_data');

      const rawValuesByCol = colIndices.map((col) =>
        dataRowIndices.map((r) => sourceEvaluated[cellKey(r, col)] ?? null),
      );

      columns = fields.map((f, idx) => ({
        index: idx,
        header: f.name || `Column ${idx + 1}`,
        col: f.col,
        inferredType: inferSqliteColumnType(rawValuesByCol[idx]),
      }));
    } else {
      const parsed = parseA1RangeInput(rangeInput);
      if (!parsed) {
        return {
          ok: false as const,
          error: 'Enter a valid A1 cell range (for example, A1:D25).',
        };
      }
      if (parsed.maxRow - parsed.minRow > 50000) {
        return {
          ok: false as const,
          error: 'Range is too large (max 50,000 rows per import).',
        };
      }
      if (parsed.maxCol - parsed.minCol > 200) {
        return {
          ok: false as const,
          error: 'Range is too wide (max 200 columns per import).',
        };
      }
      for (let c = parsed.minCol; c <= parsed.maxCol; c++) {
        colIndices.push(c);
      }
      const startRow = rangeHasHeaders ? parsed.minRow + 1 : parsed.minRow;
      for (let r = startRow; r <= parsed.maxRow; r++) {
        dataRowIndices.push(r);
      }
      label = `${sourceSheet.name}!${formatRangeA1(parsed)}`;
      suggestedTableName = sanitizeSqlIdentifier(sourceSheet.name, 'range_data');

      const rawValuesByCol = colIndices.map((col) =>
        dataRowIndices.map((r) => sourceEvaluated[cellKey(r, col)] ?? null),
      );

      columns = colIndices.map((col, idx) => {
        let header = `Column_${colIndexToLetter(col)}`;
        if (rangeHasHeaders) {
          const hk = cellKey(parsed.minRow, col);
          const ev = sourceEvaluated[hk];
          if (ev !== undefined && ev !== null && !isErrorValue(ev)) {
            const s = formatDisplayValue(ev, sourceSheet.cells[hk]?.style).trim();
            if (s) header = s;
          } else {
            const rawH = sourceSheet.cells[hk]?.raw?.trim() ?? '';
            if (rawH) header = rawH;
          }
        }
        return {
          index: idx,
          header,
          col,
          inferredType: inferSqliteColumnType(rawValuesByCol[idx]),
        };
      });
    }

    // Build raw evaluated rows (+ formatted date display strings where needed)
    let errorCellCount = 0;
    const rawRows: Array<{
      values: EvalValue[];
      formatted: Array<string | undefined>;
      isEmpty: boolean;
    }> = [];

    for (const r of dataRowIndices) {
      const values: EvalValue[] = [];
      const formatted: Array<string | undefined> = [];
      let allEmpty = true;
      for (const col of colIndices) {
        const k = cellKey(r, col);
        const ev = sourceEvaluated[k] ?? null;
        const style = sourceSheet.cells[k]?.style;
        if (isErrorValue(ev)) {
          errorCellCount += 1;
          allEmpty = false;
        } else if (ev !== null && ev !== undefined && String(ev).trim() !== '') {
          allEmpty = false;
        }
        values.push(ev);
        if (useFormattedDates && style?.numFormat && isTemporalFormat(style.numFormat) && ev !== null && !isErrorValue(ev)) {
          formatted.push(formatDisplayValue(ev, style));
        } else {
          formatted.push(undefined);
        }
      }
      if (skipEmptyRows && allEmpty) continue;
      rawRows.push({ values, formatted, isEmpty: allEmpty });
    }

    // Re-infer types when temporal formatted strings are used
    if (useFormattedDates) {
      columns = columns.map((c, idx) => {
        const hasTemporal = rawRows.some((row) => row.formatted[idx] !== undefined);
        return hasTemporal ? { ...c, inferredType: 'TEXT' as SqliteColumnType } : c;
      });
    }

    return {
      ok: true as const,
      label,
      suggestedTableName,
      columns,
      rows: rawRows,
      errorCellCount,
    };
  }, [
    sourceSheet,
    sourceKind,
    selectedTableEntry,
    selectedTableMeta,
    effectiveTableScope,
    sourceEvaluated,
    rangeInput,
    rangeHasHeaders,
    skipEmptyRows,
    useFormattedDates,
  ]);

  // Seed create-table columns whenever source changes
  const sourceSignature = extracted.ok
    ? `${extracted.label}|${extracted.columns.map((c) => `${c.header}:${c.inferredType}`).join(',')}`
    : 'invalid';

  useEffect(() => {
    if (!extracted.ok) return;
    setNewTableName(extracted.suggestedTableName);
    const deduped = deduplicateNames(extracted.columns.map((c) => c.header));
    setAddAutoId(!deduped.some((n) => n.toLowerCase() === 'id'));
    setCreateCols(
      extracted.columns.map((c, i) => ({
        sourceIndex: c.index,
        sourceHeader: c.header,
        include: true,
        name: deduped[i],
        type: c.inferredType,
        primaryKey: false,
        notNull: false,
      })),
    );
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [sourceSignature]);

  // Auto-match existing SQLite table columns to workbook source columns
  const selectedExistingTable = useMemo(
    () => targetTables.find((t) => t.name === existingTableName) ?? null,
    [targetTables, existingTableName],
  );

  useEffect(() => {
    if (!selectedExistingTable || !extracted.ok) {
      setColumnMappings({});
      return;
    }
    const next: Record<string, string> = {};
    const usedSource = new Set<number>();
    for (const col of selectedExistingTable.columns) {
      if (col.autoIncrement) {
        next[col.name] = SKIP_COLUMN_VALUE;
        continue;
      }
      const targetKey = normalizeMatchKey(col.name);
      const exactIdx = extracted.columns.findIndex(
        (sc) => !usedSource.has(sc.index) && normalizeMatchKey(sc.header) === targetKey,
      );
      if (exactIdx >= 0) {
        next[col.name] = String(extracted.columns[exactIdx].index);
        usedSource.add(extracted.columns[exactIdx].index);
      } else {
        next[col.name] = SKIP_COLUMN_VALUE;
      }
    }
    setColumnMappings(next);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [selectedExistingTable?.name, sourceSignature]);

  // Build 5-row preview based on current mode
  const preview = useMemo(() => {
    if (!open || !extracted.ok) return null;
    if (mode === 'create-table') {
      const cols = createCols.filter((c) => c.include);
      const headers = cols.map((c) => c.name || 'col');
      const rows = extracted.rows.slice(0, 5).map((r) =>
        cols.map((c) =>
          coerceValueForSqlite(r.values[c.sourceIndex], c.type, {
            emptyAsNull,
            formattedText: r.formatted[c.sourceIndex],
          }),
        ),
      );
      return { headers, rows };
    }
    if (!selectedExistingTable) return null;
    const mapped = selectedExistingTable.columns.filter(
      (c) => columnMappings[c.name] && columnMappings[c.name] !== SKIP_COLUMN_VALUE,
    );
    const headers = mapped.map((c) => c.name);
    const rows = extracted.rows.slice(0, 5).map((r) =>
      mapped.map((col) => {
        const srcIdx = Number(columnMappings[col.name]);
        return coerceValueForSqlite(r.values[srcIdx], col.type || 'TEXT', {
          emptyAsNull,
          formattedText: r.formatted[srcIdx],
        });
      }),
    );
    return { headers, rows };
  }, [open, extracted, mode, createCols, selectedExistingTable, columnMappings, emptyAsNull]);

  if (!open) return null;

  const existingTableNamesLower = new Set(targetTables.map((t) => t.name.toLowerCase()));
  const tableNameConflict =
    mode === 'create-table' &&
    newTableName.trim().length > 0 &&
    existingTableNamesLower.has(newTableName.trim().toLowerCase());

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setSubmitError(null);

    if (!extracted.ok) {
      setSubmitError(extracted.error);
      return;
    }

    const isCreatingNewDb = dbSelection === CREATE_NEW_DB_VALUE;
    const isUsingActiveSession =
      (dbSelection === ACTIVE_SESSION_VALUE && activeSqliteSession) ||
      (activeSqliteSession && activeSqliteSession.sourcePath === dbSelection);

    if (mode === 'create-table') {
      const cleanName = newTableName.trim();
      if (!cleanName) {
        setSubmitError('Enter a name for the new SQLite table.');
        return;
      }
      if (/^sqlite_/i.test(cleanName)) {
        setSubmitError('Table names starting with "sqlite_" are reserved by SQLite.');
        return;
      }
      if (!isCreatingNewDb && existingTableNamesLower.has(cleanName.toLowerCase())) {
        setSubmitError(`A table named "${cleanName}" already exists in this database.`);
        return;
      }
      const includedCols = createCols.filter((c) => c.include);
      if (includedCols.length === 0) {
        setSubmitError('Include at least one column.');
        return;
      }
      const lowerNames = new Set<string>();
      if (addAutoId) lowerNames.add('id');
      for (const c of includedCols) {
        const cn = c.name.trim();
        if (!cn) {
          setSubmitError('Every included column needs a name.');
          return;
        }
        if (lowerNames.has(cn.toLowerCase())) {
          setSubmitError(`Duplicate column name: "${cn}".`);
          return;
        }
        lowerNames.add(cn.toLowerCase());
      }
    } else {
      if (!selectedExistingTable) {
        setSubmitError('Choose an existing table to insert rows into.');
        return;
      }
      const mappedEntries = selectedExistingTable.columns.filter(
        (c) => columnMappings[c.name] && columnMappings[c.name] !== SKIP_COLUMN_VALUE,
      );
      if (mappedEntries.length === 0) {
        setSubmitError('Map at least one source column to a table column.');
        return;
      }
    }

    if (isCreatingNewDb && !newDbName.trim()) {
      setSubmitError('Enter a file name for the new SQLite database.');
      return;
    }

    setSubmitting(true);
    let tempSession: SqliteSession | null = null;
    try {
      let targetSession: SqliteSession;
      let targetPath: string | null = null;
      let targetFileName = '';

      if (isCreatingNewDb) {
        tempSession = await SqliteSession.createEmpty(newDbName.trim(), null);
        targetSession = tempSession;
      } else if (isUsingActiveSession && activeSqliteSession) {
        targetSession = activeSqliteSession;
        targetPath = activeSqliteSession.sourcePath;
        targetFileName = activeSqliteSession.fileName;
      } else {
        const bytes = await readWorkspaceFileBinary(backend, localRoot, dbSelection);
        targetFileName = baseNameOf(dbSelection);
        tempSession = await SqliteSession.open(bytes, targetFileName, dbSelection);
        targetSession = tempSession;
        targetPath = dbSelection;
      }

      let finalTableName = '';
      let insertedCount = 0;

      if (mode === 'create-table') {
        finalTableName = newTableName.trim();
        const includedCols = createCols.filter((c) => c.include);
        const colDefs: NewColumnDef[] = [];
        if (addAutoId) {
          colDefs.push({
            name: 'id',
            type: 'INTEGER',
            primaryKey: true,
            autoIncrement: true,
            notNull: true,
            defaultValue: '',
          });
        }
        for (const c of includedCols) {
          colDefs.push({
            name: c.name.trim(),
            type: c.type,
            primaryKey: !addAutoId && c.primaryKey,
            autoIncrement: false,
            notNull: c.notNull,
            defaultValue: '',
          });
        }
        const insertColNames = includedCols.map((c) => c.name.trim());
        const rows = extracted.rows.map((row) =>
          includedCols.map((c) =>
            coerceValueForSqlite(row.values[c.sourceIndex], c.type, {
              emptyAsNull,
              formattedText: row.formatted[c.sourceIndex],
            }),
          ),
        );
        const res = targetSession.createTableAndInsertRows(
          finalTableName,
          colDefs,
          insertColNames,
          rows,
        );
        insertedCount = res.inserted;
      } else {
        finalTableName = selectedExistingTable!.name;
        const mappedCols = selectedExistingTable!.columns.filter(
          (c) => columnMappings[c.name] && columnMappings[c.name] !== SKIP_COLUMN_VALUE,
        );
        const insertColNames = mappedCols.map((c) => c.name);
        const rows = extracted.rows.map((row) =>
          mappedCols.map((col) => {
            const srcIdx = Number(columnMappings[col.name]);
            return coerceValueForSqlite(row.values[srcIdx], col.type || 'TEXT', {
              emptyAsNull,
              formattedText: row.formatted[srcIdx],
            });
          }),
        );
        insertedCount = targetSession.bulkInsertRows(finalTableName, insertColNames, rows);
      }

      const bytes = targetSession.exportBytes();
      if (isCreatingNewDb) {
        targetPath = await createWorkspaceSqliteFile(backend, localRoot, '', newDbName.trim(), bytes);
        targetFileName = baseNameOf(targetPath);
      } else if (targetPath) {
        await writeWorkspaceFileBinary(backend, localRoot, targetPath, bytes);
      }

      setCompleted({
        fileName: targetFileName,
        sourcePath: targetPath,
        tableName: finalTableName,
        inserted: insertedCount,
        mode,
      });

      await onDbUpdated({
        sourcePath: targetPath,
        fileName: targetFileName,
        tableName: finalTableName,
        mode,
        insertedCount,
        openInExplorer: false,
      });
    } catch (err) {
      setSubmitError(
        err instanceof Error ? err.message : 'Could not write to the SQLite database.',
      );
    } finally {
      tempSession?.close();
      setSubmitting(false);
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 p-3 sm:p-4 backdrop-blur-[1px]"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget && !submitting) onClose();
      }}
      role="dialog"
      aria-modal="true"
      aria-label="Send to SQLite database"
    >
      <div className="flex max-h-[92vh] w-full max-w-3xl flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-2xl">
        {/* Header */}
        <div className="flex items-center justify-between border-b border-slate-200 px-4 py-3 shrink-0">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#0D6E52] shrink-0">
              <Database className="h-4 w-4" />
            </div>
            <div className="min-w-0">
              <h2 className="text-sm font-semibold text-slate-900 leading-tight">
                Send to SQLite Database
              </h2>
              <p className="text-[11px] text-slate-500 truncate">
                Create a new SQLite table or append rows from a workbook table or cell range.
              </p>
            </div>
          </div>
          <button
            type="button"
            disabled={submitting}
            onClick={onClose}
            className="flex h-8 w-8 items-center justify-center rounded-md text-slate-400 hover:bg-slate-100 hover:text-slate-700 cursor-pointer shrink-0 disabled:opacity-50"
            aria-label="Close"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {completed ? (
          <div className="flex flex-1 flex-col items-center justify-center p-8 text-center">
            <div className="mb-3 flex h-12 w-12 items-center justify-center rounded-full bg-[#ECFDF5] text-[#0D6E52]">
              <CheckCircle2 className="h-6 w-6" />
            </div>
            <h3 className="text-base font-semibold text-slate-900">
              {completed.mode === 'create-table'
                ? `Created table “${completed.tableName}”`
                : `Inserted rows into “${completed.tableName}”`}
            </h3>
            <p className="mt-1.5 text-sm text-slate-600">
              {completed.inserted.toLocaleString()}{' '}
              {completed.inserted === 1 ? 'row' : 'rows'} saved to{' '}
              <span className="font-mono text-xs font-semibold text-slate-800">
                {completed.fileName}
              </span>
              .
            </p>
            <div className="mt-6 flex flex-wrap items-center justify-center gap-2.5">
              <button
                type="button"
                onClick={() => {
                  void onDbUpdated({
                    sourcePath: completed.sourcePath,
                    fileName: completed.fileName,
                    tableName: completed.tableName,
                    mode: completed.mode,
                    insertedCount: completed.inserted,
                    openInExplorer: true,
                  });
                  onClose();
                }}
                className="inline-flex h-9 items-center gap-1.5 rounded-lg bg-[#0D6E52] px-4 text-xs font-semibold text-white hover:bg-[#0A5842] cursor-pointer"
              >
                <Database className="h-3.5 w-3.5" />
                Open in SQLite Explorer
              </button>
              <button
                type="button"
                onClick={onClose}
                className="inline-flex h-9 items-center rounded-lg border border-slate-300 bg-white px-4 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
              >
                Done
              </button>
            </div>
          </div>
        ) : (
          <form onSubmit={(e) => void handleSubmit(e)} className="flex flex-1 flex-col min-h-0">
            <div className="flex-1 overflow-y-auto px-4 py-3.5 space-y-4 grid-scroll">
              {/* Source Section */}
              <div className="rounded-lg border border-slate-200 bg-slate-50/70 p-3 space-y-2.5">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <span className="text-xs font-semibold text-slate-800">1. Source data</span>
                  <div className="inline-flex rounded-md border border-slate-200 bg-white p-0.5 text-[11px]">
                    <button
                      type="button"
                      onClick={() => setSourceKind('table')}
                      disabled={allTables.length === 0}
                      className={`rounded px-2.5 py-1 font-medium cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed ${
                        sourceKind === 'table'
                          ? 'bg-[#ECFDF5] text-[#065F46]'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      Table ({allTables.length})
                    </button>
                    <button
                      type="button"
                      onClick={() => setSourceKind('range')}
                      className={`rounded px-2.5 py-1 font-medium cursor-pointer ${
                        sourceKind === 'range'
                          ? 'bg-[#ECFDF5] text-[#065F46]'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      Cell range
                    </button>
                  </div>
                </div>

                {sourceKind === 'table' ? (
                  <div className="space-y-2">
                    <div className="flex flex-col sm:flex-row sm:items-center gap-2">
                      <select
                        value={selectedTableId}
                        onChange={(e) => setSelectedTableId(e.target.value)}
                        className="h-8 flex-1 rounded-md border border-slate-300 bg-white px-2.5 text-xs text-slate-800 focus:border-[#0D6E52] focus:outline-none"
                      >
                        {allTables.map(({ sheet, table }) => (
                          <option key={table.id} value={table.id}>
                            {sheet.name} — {table.name} ({formatRangeA1(table.range)})
                          </option>
                        ))}
                      </select>
                      {extracted.ok && (
                        <span className="text-[11px] text-slate-500 shrink-0 tabular-nums">
                          {extracted.columns.length} {extracted.columns.length === 1 ? 'col' : 'cols'} ·{' '}
                          {extracted.rows.length.toLocaleString()}{' '}
                          {extracted.rows.length === 1 ? 'row' : 'rows'}
                        </span>
                      )}
                    </div>
                    {selectedTableMeta?.intersection && (
                      <div className="flex flex-wrap items-center gap-2 text-[11px]">
                        <span className="text-slate-500 font-medium">Include:</span>
                        <div className="inline-flex rounded-md border border-slate-200 bg-white p-0.5">
                          <button
                            type="button"
                            onClick={() => setTableScope('all')}
                            className={`rounded px-2 py-0.5 font-medium cursor-pointer ${
                              effectiveTableScope === 'all'
                                ? 'bg-[#ECFDF5] text-[#065F46]'
                                : 'text-slate-600 hover:text-slate-900'
                            }`}
                          >
                            All table data ({selectedTableMeta.totalRows}{' '}
                            {selectedTableMeta.totalRows === 1 ? 'row' : 'rows'} ·{' '}
                            {selectedTableMeta.totalCols}{' '}
                            {selectedTableMeta.totalCols === 1 ? 'col' : 'cols'})
                          </button>
                          <button
                            type="button"
                            onClick={() => setTableScope('selected')}
                            className={`rounded px-2 py-0.5 font-medium cursor-pointer ${
                              effectiveTableScope === 'selected'
                                ? 'bg-[#ECFDF5] text-[#065F46]'
                                : 'text-slate-600 hover:text-slate-900'
                            }`}
                          >
                            Selected cells ({formatRangeA1(selectedTableMeta.intersection)})
                          </button>
                        </div>
                        {effectiveTableScope === 'selected' && (
                          <span className="text-[10.5px] text-[#065F46]">
                            Uses table headers
                          </span>
                        )}
                      </div>
                    )}
                  </div>
                ) : (
                  <div className="flex flex-wrap items-center gap-2">
                    <select
                      value={rangeSheetId}
                      onChange={(e) => setRangeSheetId(e.target.value)}
                      className="h-8 rounded-md border border-slate-300 bg-white px-2.5 text-xs text-slate-800 focus:border-[#0D6E52] focus:outline-none"
                    >
                      {workbook.sheets
                        .filter((s) => !s.dashboard)
                        .map((s) => (
                          <option key={s.id} value={s.id}>
                            {s.name}
                          </option>
                        ))}
                    </select>
                    <input
                      type="text"
                      value={rangeInput}
                      onChange={(e) => setRangeInput(e.target.value)}
                      placeholder="A1:D25"
                      className="h-8 w-32 rounded-md border border-slate-300 bg-white px-2.5 font-mono text-xs text-slate-800 focus:border-[#0D6E52] focus:outline-none"
                    />
                    <label className="inline-flex items-center gap-1.5 text-xs text-slate-700 cursor-pointer select-none">
                      <input
                        type="checkbox"
                        checked={rangeHasHeaders}
                        onChange={(e) => setRangeHasHeaders(e.target.checked)}
                        className="rounded border-slate-300 text-[#0D6E52] focus:ring-[#0D6E52]"
                      />
                      First row is header
                    </label>
                    {extracted.ok && (
                      <span className="ml-auto text-[11px] text-slate-500 tabular-nums">
                        {extracted.columns.length} cols · {extracted.rows.length.toLocaleString()}{' '}
                        {extracted.rows.length === 1 ? 'row' : 'rows'}
                      </span>
                    )}
                  </div>
                )}

                {!extracted.ok && (
                  <div className="flex items-center gap-1.5 text-xs text-red-600">
                    <AlertCircle className="h-3.5 w-3.5 shrink-0" />
                    <span>{extracted.error}</span>
                  </div>
                )}
                {extracted.ok && extracted.errorCellCount > 0 && (
                  <div className="text-[11px] text-amber-700">
                    Note: {extracted.errorCellCount} formula error{' '}
                    {extracted.errorCellCount === 1 ? 'cell' : 'cells'} will be written as NULL.
                  </div>
                )}
              </div>

              {/* Target Database & Mode */}
              <div className="rounded-lg border border-slate-200 bg-white p-3 space-y-3">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <span className="text-xs font-semibold text-slate-800">
                    2. Target SQLite database
                  </span>
                  <div className="inline-flex rounded-md border border-slate-200 bg-slate-50 p-0.5 text-[11px]">
                    <button
                      type="button"
                      onClick={() => setMode('create-table')}
                      className={`inline-flex items-center gap-1 rounded px-2.5 py-1 font-medium cursor-pointer ${
                        mode === 'create-table'
                          ? 'bg-white text-[#065F46] shadow-xs'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      <Plus className="h-3 w-3" />
                      Create new table
                    </button>
                    <button
                      type="button"
                      disabled={canCreateNewDbMode || !hasExistingDb}
                      onClick={() => setMode('insert-rows')}
                      className={`inline-flex items-center gap-1 rounded px-2.5 py-1 font-medium cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed ${
                        mode === 'insert-rows'
                          ? 'bg-white text-[#065F46] shadow-xs'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      <Table2 className="h-3 w-3" />
                      Insert into existing
                    </button>
                  </div>
                </div>

                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                  <div>
                    <label className="block text-[11px] font-medium text-slate-600 mb-1">
                      Database file
                    </label>
                    <select
                      value={dbSelection}
                      onChange={(e) => setDbSelection(e.target.value)}
                      className="h-8 w-full rounded-md border border-slate-300 bg-white px-2.5 text-xs text-slate-800 focus:border-[#0D6E52] focus:outline-none"
                    >
                      {activeSqliteSession && !activeSqliteSession.sourcePath && (
                        <option value={ACTIVE_SESSION_VALUE}>
                          {activeSqliteSession.fileName} (open local session)
                        </option>
                      )}
                      {workspaceDbFiles.map((f) => (
                        <option key={f.path} value={f.path}>
                          {f.path}
                          {activeSqliteSession?.sourcePath === f.path ? ' (connected)' : ''}
                        </option>
                      ))}
                      <option value={CREATE_NEW_DB_VALUE}>+ Create new .db file in {workspaceLabel}…</option>
                    </select>
                  </div>

                  {dbSelection === CREATE_NEW_DB_VALUE ? (
                    <div>
                      <label className="block text-[11px] font-medium text-slate-600 mb-1">
                        New database file name
                      </label>
                      <input
                        type="text"
                        value={newDbName}
                        onChange={(e) => setNewDbName(e.target.value)}
                        placeholder="data.db"
                        className="h-8 w-full rounded-md border border-slate-300 bg-white px-2.5 font-mono text-xs text-slate-800 focus:border-[#0D6E52] focus:outline-none"
                      />
                    </div>
                  ) : mode === 'create-table' ? (
                    <div>
                      <label className="block text-[11px] font-medium text-slate-600 mb-1">
                        New table name
                      </label>
                      <input
                        type="text"
                        value={newTableName}
                        onChange={(e) => setNewTableName(e.target.value)}
                        placeholder="my_table"
                        className={`h-8 w-full rounded-md border bg-white px-2.5 font-mono text-xs text-slate-800 focus:outline-none ${
                          tableNameConflict
                            ? 'border-red-400 focus:border-red-500'
                            : 'border-slate-300 focus:border-[#0D6E52]'
                        }`}
                      />
                      {tableNameConflict && (
                        <p className="mt-1 text-[11px] text-red-600">
                          Table already exists — pick a new name or switch to Insert into existing.
                        </p>
                      )}
                    </div>
                  ) : (
                    <div>
                      <label className="block text-[11px] font-medium text-slate-600 mb-1">
                        Existing table
                      </label>
                      <select
                        value={existingTableName}
                        onChange={(e) => setExistingTableName(e.target.value)}
                        disabled={loadingDb || targetTables.length === 0}
                        className="h-8 w-full rounded-md border border-slate-300 bg-white px-2.5 text-xs text-slate-800 focus:border-[#0D6E52] focus:outline-none disabled:opacity-60"
                      >
                        {targetTables.length === 0 ? (
                          <option value="">
                            {loadingDb ? 'Loading tables…' : 'No tables in this DB'}
                          </option>
                        ) : (
                          targetTables.map((t) => (
                            <option key={t.name} value={t.name}>
                              {t.name} ({t.rowCount !== null ? `${t.rowCount.toLocaleString()} rows` : 'table'})
                            </option>
                          ))
                        )}
                      </select>
                    </div>
                  )}
                </div>

                {dbSelection === CREATE_NEW_DB_VALUE && (
                  <div className="max-w-xs">
                    <label className="block text-[11px] font-medium text-slate-600 mb-1">
                      New table name
                    </label>
                    <input
                      type="text"
                      value={newTableName}
                      onChange={(e) => setNewTableName(e.target.value)}
                      placeholder="my_table"
                      className="h-8 w-full rounded-md border border-slate-300 bg-white px-2.5 font-mono text-xs text-slate-800 focus:border-[#0D6E52] focus:outline-none"
                    />
                  </div>
                )}

                {dbLoadError && (
                  <div className="rounded-md border border-red-200 bg-red-50 px-2.5 py-1.5 text-xs text-red-700">
                    {dbLoadError}
                  </div>
                )}
              </div>

              {/* Column Schema / Mapping */}
              {extracted.ok && mode === 'create-table' && (
                <div className="rounded-lg border border-slate-200 bg-white overflow-hidden">
                  <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 bg-slate-50/70 px-3 py-2">
                    <span className="text-xs font-semibold text-slate-800">
                      3. Define table columns
                    </span>
                    <label className="inline-flex items-center gap-1.5 text-[11px] text-slate-700 cursor-pointer select-none">
                      <input
                        type="checkbox"
                        checked={addAutoId}
                        onChange={(e) => setAddAutoId(e.target.checked)}
                        className="rounded border-slate-300 text-[#0D6E52] focus:ring-[#0D6E52]"
                      />
                      Add auto-increment <span className="font-mono font-semibold">id</span> PK
                    </label>
                  </div>
                  <div className="max-h-56 overflow-y-auto grid-scroll">
                    <table className="w-full text-xs">
                      <thead className="sticky top-0 bg-slate-50 text-[10px] font-semibold uppercase tracking-wide text-slate-500 border-b border-slate-200">
                        <tr>
                          <th className="w-8 px-2 py-1.5 text-center">Use</th>
                          <th className="px-2 py-1.5 text-left">Source header</th>
                          <th className="px-2 py-1.5 text-left">SQLite column</th>
                          <th className="w-28 px-2 py-1.5 text-left">Type</th>
                          {!addAutoId && <th className="w-10 px-2 py-1.5 text-center">PK</th>}
                          <th className="w-16 px-2 py-1.5 text-center">Not null</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {createCols.map((col, idx) => (
                          <tr key={col.sourceIndex} className={col.include ? '' : 'opacity-45'}>
                            <td className="px-2 py-1.5 text-center">
                              <input
                                type="checkbox"
                                checked={col.include}
                                onChange={(e) =>
                                  setCreateCols((prev) =>
                                    prev.map((c, i) =>
                                      i === idx ? { ...c, include: e.target.checked } : c,
                                    ),
                                  )
                                }
                                className="rounded border-slate-300 text-[#0D6E52] focus:ring-[#0D6E52]"
                              />
                            </td>
                            <td className="px-2 py-1.5 text-slate-600 truncate max-w-[140px]" title={col.sourceHeader}>
                              {col.sourceHeader}
                            </td>
                            <td className="px-2 py-1.5">
                              <input
                                type="text"
                                value={col.name}
                                disabled={!col.include}
                                onChange={(e) =>
                                  setCreateCols((prev) =>
                                    prev.map((c, i) =>
                                      i === idx ? { ...c, name: e.target.value } : c,
                                    ),
                                  )
                                }
                                className="h-7 w-full rounded border border-slate-300 bg-white px-2 font-mono text-[11px] text-slate-800 focus:border-[#0D6E52] focus:outline-none disabled:bg-slate-50"
                              />
                            </td>
                            <td className="px-2 py-1.5">
                              <select
                                value={col.type}
                                disabled={!col.include}
                                onChange={(e) =>
                                  setCreateCols((prev) =>
                                    prev.map((c, i) =>
                                      i === idx
                                        ? { ...c, type: e.target.value as SqliteColumnType }
                                        : c,
                                    ),
                                  )
                                }
                                className="h-7 w-full rounded border border-slate-300 bg-white px-1.5 text-[11px] font-medium text-slate-800 focus:border-[#0D6E52] focus:outline-none disabled:bg-slate-50"
                              >
                                {SQLITE_COLUMN_TYPES.map((t) => (
                                  <option key={t} value={t}>
                                    {t}
                                  </option>
                                ))}
                              </select>
                            </td>
                            {!addAutoId && (
                              <td className="px-2 py-1.5 text-center">
                                <input
                                  type="checkbox"
                                  checked={col.primaryKey}
                                  disabled={!col.include}
                                  onChange={(e) =>
                                    setCreateCols((prev) =>
                                      prev.map((c, i) =>
                                        i === idx ? { ...c, primaryKey: e.target.checked } : c,
                                      ),
                                    )
                                  }
                                  className="rounded border-slate-300 text-[#0D6E52] focus:ring-[#0D6E52]"
                                />
                              </td>
                            )}
                            <td className="px-2 py-1.5 text-center">
                              <input
                                type="checkbox"
                                checked={col.notNull}
                                disabled={!col.include}
                                onChange={(e) =>
                                  setCreateCols((prev) =>
                                    prev.map((c, i) =>
                                      i === idx ? { ...c, notNull: e.target.checked } : c,
                                    ),
                                  )
                                }
                                className="rounded border-slate-300 text-[#0D6E52] focus:ring-[#0D6E52]"
                              />
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}

              {extracted.ok && mode === 'insert-rows' && (
                <div className="rounded-lg border border-slate-200 bg-white overflow-hidden">
                  <div className="flex items-center justify-between gap-2 border-b border-slate-200 bg-slate-50/70 px-3 py-2">
                    <span className="text-xs font-semibold text-slate-800">
                      3. Map columns into {selectedExistingTable?.name || 'table'}
                    </span>
                    <span className="text-[11px] text-slate-500">
                      Auto-matched by column name
                    </span>
                  </div>
                  {!selectedExistingTable ? (
                    <div className="p-4 text-xs text-slate-500">
                      {loadingDb
                        ? 'Reading database schema…'
                        : 'No tables exist in this database yet. Switch to “Create new table” instead.'}
                    </div>
                  ) : (
                    <div className="max-h-56 overflow-y-auto grid-scroll">
                      <table className="w-full text-xs">
                        <thead className="sticky top-0 bg-slate-50 text-[10px] font-semibold uppercase tracking-wide text-slate-500 border-b border-slate-200">
                          <tr>
                            <th className="px-3 py-1.5 text-left">SQLite column</th>
                            <th className="w-24 px-2 py-1.5 text-left">Type</th>
                            <th className="px-3 py-1.5 text-left">Source column</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100">
                          {selectedExistingTable.columns.map((col) => {
                            const requiredWarning =
                              col.notnull &&
                              !col.autoIncrement &&
                              col.defaultValue === null &&
                              (columnMappings[col.name] ?? SKIP_COLUMN_VALUE) === SKIP_COLUMN_VALUE;
                            return (
                              <tr key={col.name}>
                                <td className="px-3 py-1.5 font-mono text-[11px] text-slate-800">
                                  {col.name}
                                  {col.autoIncrement && (
                                    <span className="ml-1.5 font-sans text-[10px] text-slate-400">
                                      auto
                                    </span>
                                  )}
                                  {col.notnull && !col.autoIncrement && (
                                    <span className="ml-1.5 font-sans text-[10px] text-amber-600">
                                      required
                                    </span>
                                  )}
                                </td>
                                <td className="px-2 py-1.5 font-mono text-[10px] text-slate-500">
                                  {col.type || 'ANY'}
                                </td>
                                <td className="px-3 py-1.5">
                                  <select
                                    value={columnMappings[col.name] ?? SKIP_COLUMN_VALUE}
                                    onChange={(e) =>
                                      setColumnMappings((prev) => ({
                                        ...prev,
                                        [col.name]: e.target.value,
                                      }))
                                    }
                                    className={`h-7 w-full rounded border bg-white px-2 text-[11px] text-slate-800 focus:outline-none ${
                                      requiredWarning
                                        ? 'border-amber-400 focus:border-amber-500'
                                        : 'border-slate-300 focus:border-[#0D6E52]'
                                    }`}
                                  >
                                    <option value={SKIP_COLUMN_VALUE}>
                                      (skip / default)
                                    </option>
                                    {extracted.columns.map((sc) => (
                                      <option key={sc.index} value={String(sc.index)}>
                                        {sc.header}
                                      </option>
                                    ))}
                                  </select>
                                </td>
                              </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    </div>
                  )}
                </div>
              )}

              {/* Import Options */}
              <div className="flex flex-wrap items-center gap-x-5 gap-y-2 text-xs text-slate-700 px-0.5">
                <label className="inline-flex items-center gap-1.5 cursor-pointer select-none">
                  <input
                    type="checkbox"
                    checked={skipEmptyRows}
                    onChange={(e) => setSkipEmptyRows(e.target.checked)}
                    className="rounded border-slate-300 text-[#0D6E52] focus:ring-[#0D6E52]"
                  />
                  Skip completely empty rows
                </label>
                <label className="inline-flex items-center gap-1.5 cursor-pointer select-none">
                  <input
                    type="checkbox"
                    checked={emptyAsNull}
                    onChange={(e) => setEmptyAsNull(e.target.checked)}
                    className="rounded border-slate-300 text-[#0D6E52] focus:ring-[#0D6E52]"
                  />
                  Treat blank cells as NULL
                </label>
                <label className="inline-flex items-center gap-1.5 cursor-pointer select-none">
                  <input
                    type="checkbox"
                    checked={useFormattedDates}
                    onChange={(e) => setUseFormattedDates(e.target.checked)}
                    className="rounded border-slate-300 text-[#0D6E52] focus:ring-[#0D6E52]"
                  />
                  Format date cells as text
                </label>
              </div>

              {/* Preview */}
              {preview && preview.headers.length > 0 && extracted.ok && (
                <div className="rounded-lg border border-slate-200 bg-white overflow-hidden">
                  <div className="flex items-center justify-between border-b border-slate-200 bg-slate-50/70 px-3 py-1.5 text-[11px] text-slate-600">
                    <span className="font-semibold text-slate-700">Preview</span>
                    <span className="tabular-nums">
                      Showing {Math.min(5, preview.rows.length)} of{' '}
                      {extracted.rows.length.toLocaleString()} rows
                    </span>
                  </div>
                  <div className="overflow-x-auto grid-scroll">
                    <table className="w-full text-[11px]">
                      <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                        <tr>
                          {preview.headers.map((h, i) => (
                            <th
                              key={i}
                              className="px-2.5 py-1.5 text-left font-mono font-semibold whitespace-nowrap"
                            >
                              {h}
                            </th>
                          ))}
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {preview.rows.length === 0 ? (
                          <tr>
                            <td
                              colSpan={preview.headers.length}
                              className="px-3 py-3 text-center text-slate-400"
                            >
                              {mode === 'create-table'
                                ? 'No data rows — an empty table with this schema will be created.'
                                : 'No rows to insert.'}
                            </td>
                          </tr>
                        ) : (
                          preview.rows.map((row, rIdx) => (
                            <tr key={rIdx}>
                              {row.map((cell, cIdx) => (
                                <td
                                  key={cIdx}
                                  className="px-2.5 py-1 whitespace-nowrap max-w-[180px] truncate text-slate-800"
                                >
                                  {cell === null ? (
                                    <span className="italic text-slate-400">NULL</span>
                                  ) : (
                                    String(cell)
                                  )}
                                </td>
                              ))}
                            </tr>
                          ))
                        )}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}

              {submitError && (
                <div className="flex items-start gap-2 rounded-lg border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-700">
                  <AlertCircle className="h-4 w-4 shrink-0 mt-0.5" />
                  <span>{submitError}</span>
                </div>
              )}
            </div>

            {/* Footer */}
            <div className="flex items-center justify-between gap-2 border-t border-slate-200 bg-slate-50/70 px-4 py-2.5 shrink-0">
              <span className="text-[11px] text-slate-500 truncate">
                {extracted.ok ? `Source: ${extracted.label}` : ''}
              </span>
              <div className="flex items-center gap-2 shrink-0">
                <button
                  type="button"
                  disabled={submitting}
                  onClick={onClose}
                  className="h-8 rounded-md border border-slate-300 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer disabled:opacity-50"
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  disabled={submitting || !extracted.ok || loadingDb || tableNameConflict}
                  className="inline-flex h-8 items-center gap-1.5 rounded-md bg-[#0D6E52] px-4 text-xs font-semibold text-white hover:bg-[#0A5842] cursor-pointer disabled:opacity-50 disabled:cursor-not-allowed"
                >
                  <Check className="h-3.5 w-3.5" />
                  {submitting
                    ? 'Saving…'
                    : mode === 'create-table'
                      ? 'Create table & insert'
                      : `Insert ${extracted.ok ? extracted.rows.length.toLocaleString() : ''} rows`}
                </button>
              </div>
            </div>
          </form>
        )}
      </div>
    </div>
  );
};
