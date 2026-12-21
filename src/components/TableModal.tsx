import {
  Check,
  Copy,
  Plus,
  Table2,
  Trash2,
  X,
} from 'lucide-react';
import React, { useEffect, useMemo, useState } from 'react';
import {
  TABLE_THEME_LIST,
  detectNewTableRange,
  findOverlappingTable,
  formatRangeA1,
  formatStructuredRef,
  getTableColumnFields,
  getTableDataBounds,
  parseA1RangeInput,
  suggestTableName,
  validateTableName,
} from '../spreadsheet/tableUtils';
import type {
  EvalValue,
  NormalizedRange,
  SheetData,
  SheetTable,
  TableStyleId,
  WorkbookData,
} from '../spreadsheet/types';

export interface TableModalProps {
  open: boolean;
  initialMode: 'create' | 'manage';
  initialTableId?: string | null;
  workbook: WorkbookData;
  activeSheet: SheetData;
  activeEvaluated: Record<string, EvalValue>;
  selection: NormalizedRange;
  onClose: () => void;
  onCreateTable: (opts: {
    name: string;
    range: NormalizedRange;
    hasHeaders: boolean;
    bandedRows: boolean;
    showTotalsRow: boolean;
    style: TableStyleId;
    seedBlankHeaders: boolean;
  }) => void;
  onUpdateTable: (
    sheetId: string,
    tableId: string,
    updates: {
      name?: string;
      range?: NormalizedRange;
      bandedRows?: boolean;
      showTotalsRow?: boolean;
      style?: TableStyleId;
    },
  ) => void;
  onConvertToRange: (sheetId: string, tableId: string) => void;
  onJumpToTable: (sheetId: string, range: NormalizedRange) => void;
  onCopyText: (text: string, label: string) => void;
}

export const TableModal: React.FC<TableModalProps> = ({
  open,
  initialMode,
  initialTableId,
  workbook,
  activeSheet,
  activeEvaluated,
  selection,
  onClose,
  onCreateTable,
  onUpdateTable,
  onConvertToRange,
  onJumpToTable,
  onCopyText,
}) => {
  const [tab, setTab] = useState<'create' | 'manage'>(initialMode);
  const [selectedTableId, setSelectedTableId] = useState<string | null>(initialTableId ?? null);

  // Create form state
  const detected = useMemo(
    () => detectNewTableRange(activeSheet, selection),
    // Re-detect only when modal opens or selection changes
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [open, activeSheet.id, selection.minRow, selection.maxRow, selection.minCol, selection.maxCol],
  );
  const [createName, setCreateName] = useState('');
  const [createRangeText, setCreateRangeText] = useState('');
  const [createBanded, setCreateBanded] = useState(true);
  const [createTotals, setCreateTotals] = useState(false);
  const [createStyle, setCreateStyle] = useState<TableStyleId>('emerald');
  const [createError, setCreateError] = useState<string | null>(null);

  // Edit form state
  const [editName, setEditName] = useState('');
  const [editRangeText, setEditRangeText] = useState('');
  const [editBanded, setEditBanded] = useState(true);
  const [editTotals, setEditTotals] = useState(false);
  const [editStyle, setEditStyle] = useState<TableStyleId>('emerald');
  const [editError, setEditError] = useState<string | null>(null);
  const [copiedRef, setCopiedRef] = useState<string | null>(null);

  const allTables = useMemo(() => {
    const out: Array<{ table: SheetTable; sheet: SheetData }> = [];
    for (const s of workbook.sheets) {
      for (const t of s.tables ?? []) {
        out.push({ table: t, sheet: s });
      }
    }
    return out;
  }, [workbook.sheets]);

  const selectedEntry = useMemo(
    () => allTables.find((e) => e.table.id === selectedTableId) ?? allTables[0] ?? null,
    [allTables, selectedTableId],
  );

  // Reset forms when opened
  useEffect(() => {
    if (!open) return;
    setTab(initialMode === 'manage' && allTables.length > 0 ? 'manage' : 'create');
    setSelectedTableId(initialTableId ?? allTables[0]?.table.id ?? null);
    setCreateName(suggestTableName(workbook));
    setCreateRangeText(formatRangeA1(detected.range));
    setCreateBanded(true);
    setCreateTotals(false);
    setCreateStyle('emerald');
    setCreateError(null);
    setEditError(null);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [open, initialMode, initialTableId]);

  // Sync edit inputs when selected table changes
  useEffect(() => {
    if (!selectedEntry) return;
    setEditName(selectedEntry.table.name);
    setEditRangeText(formatRangeA1(selectedEntry.table.range));
    setEditBanded(selectedEntry.table.bandedRows !== false);
    setEditTotals(Boolean(selectedEntry.table.showTotalsRow));
    setEditStyle(selectedEntry.table.style ?? 'emerald');
    setEditError(null);
  }, [selectedEntry?.table.id, selectedEntry?.table.name, selectedEntry?.table.range, selectedEntry?.table.bandedRows, selectedEntry?.table.showTotalsRow, selectedEntry?.table.style]);

  // Close on Escape
  useEffect(() => {
    if (!open) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation();
        onClose();
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [open, onClose]);

  if (!open) return null;

  const isBlankSelection =
    detected.isBlankTemplate &&
    createRangeText.trim().toUpperCase() === formatRangeA1(detected.range).toUpperCase();

  const handleCopy = (text: string) => {
    onCopyText(text, text);
    setCopiedRef(text);
    window.setTimeout(() => setCopiedRef((cur) => (cur === text ? null : cur)), 1400);
  };

  const handleCreateSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const nameCheck = validateTableName(createName, workbook);
    if (!nameCheck.ok) {
      setCreateError(nameCheck.error);
      return;
    }
    const parsed = parseA1RangeInput(createRangeText);
    if (!parsed) {
      setCreateError('Enter a valid range like A1:D10.');
      return;
    }
    if (parsed.maxRow >= activeSheet.rowCount || parsed.maxCol >= activeSheet.colCount) {
      setCreateError(
        `Range exceeds sheet bounds (${activeSheet.rowCount} rows × ${activeSheet.colCount} cols).`,
      );
      return;
    }
    if (parsed.maxRow <= parsed.minRow) {
      setCreateError('A table needs at least a header row and one data row.');
      return;
    }
    const overlap = findOverlappingTable(activeSheet.tables, parsed);
    if (overlap) {
      setCreateError(`Range overlaps existing table "${overlap.name}".`);
      return;
    }
    setCreateError(null);
    onCreateTable({
      name: nameCheck.name,
      range: parsed,
      hasHeaders: true,
      bandedRows: createBanded,
      showTotalsRow: createTotals,
      style: createStyle,
      seedBlankHeaders: isBlankSelection,
    });
    onClose();
  };

  const handleSaveEdit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!selectedEntry) return;
    const { table, sheet } = selectedEntry;
    const nameCheck = validateTableName(editName, workbook, table.id);
    if (!nameCheck.ok) {
      setEditError(nameCheck.error);
      return;
    }
    const parsed = parseA1RangeInput(editRangeText);
    if (!parsed) {
      setEditError('Enter a valid range like A1:D10.');
      return;
    }
    if (parsed.maxRow >= sheet.rowCount || parsed.maxCol >= sheet.colCount) {
      setEditError(`Range exceeds sheet bounds (${sheet.rowCount} rows × ${sheet.colCount} cols).`);
      return;
    }
    if (parsed.maxRow <= parsed.minRow) {
      setEditError('A table needs at least a header row and one data row.');
      return;
    }
    const overlap = findOverlappingTable(sheet.tables, parsed, table.id);
    if (overlap) {
      setEditError(`Range overlaps existing table "${overlap.name}".`);
      return;
    }
    setEditError(null);
    onUpdateTable(sheet.id, table.id, {
      name: nameCheck.name,
      range: parsed,
      bandedRows: editBanded,
      showTotalsRow: editTotals,
      style: editStyle,
    });
    onClose();
  };

  const selectedFields = selectedEntry
    ? getTableColumnFields(
        selectedEntry.table,
        selectedEntry.sheet,
        selectedEntry.sheet.id === activeSheet.id ? activeEvaluated : undefined,
      )
    : [];
  const selectedDataBounds = selectedEntry ? getTableDataBounds(selectedEntry.table) : null;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-3 sm:p-4 backdrop-blur-[1px]"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
      role="dialog"
      aria-modal="true"
      aria-label="Tables"
    >
      <div className="flex w-full max-w-[600px] max-h-[88vh] flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-2xl">
        {/* Header */}
        <div className="flex items-center justify-between border-b border-slate-200 px-4 py-3">
          <div className="flex items-center gap-2 min-w-0">
            <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#0D6E52] shrink-0">
              <Table2 className="h-4 w-4" />
            </div>
            <div className="min-w-0">
              <h2 className="text-sm font-semibold text-slate-900 leading-tight">Tables</h2>
              <p className="text-[11px] text-slate-500 truncate">
                Name structured tables and reference fields like{' '}
                <span className="font-mono text-slate-700">Sales[Amount]</span> in any formula
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="flex h-8 w-8 items-center justify-center rounded-md text-slate-400 hover:bg-slate-100 hover:text-slate-700 cursor-pointer shrink-0"
            aria-label="Close"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Mode Tabs */}
        <div className="flex items-center gap-1 border-b border-slate-200 bg-slate-50/80 px-4 pt-2">
          <button
            type="button"
            onClick={() => setTab('create')}
            className={`inline-flex items-center gap-1.5 rounded-t-md border-b-2 px-3 py-2 text-xs font-medium transition-colors cursor-pointer ${
              tab === 'create'
                ? 'border-[#0D6E52] bg-white text-[#065F46]'
                : 'border-transparent text-slate-600 hover:text-slate-900'
            }`}
          >
            <Plus className="h-3.5 w-3.5" />
            Create / Convert
          </button>
          <button
            type="button"
            onClick={() => setTab('manage')}
            className={`inline-flex items-center gap-1.5 rounded-t-md border-b-2 px-3 py-2 text-xs font-medium transition-colors cursor-pointer ${
              tab === 'manage'
                ? 'border-[#0D6E52] bg-white text-[#065F46]'
                : 'border-transparent text-slate-600 hover:text-slate-900'
            }`}
          >
            <Table2 className="h-3.5 w-3.5" />
            Workbook Tables ({allTables.length})
          </button>
        </div>

        {/* Body */}
        <div className="flex-1 overflow-y-auto p-4 grid-scroll">
          {tab === 'create' ? (
            <form onSubmit={handleCreateSubmit} className="space-y-4">
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                    Table name
                  </label>
                  <input
                    type="text"
                    value={createName}
                    onChange={(e) => {
                      setCreateName(e.target.value);
                      if (createError) setCreateError(null);
                    }}
                    placeholder="e.g. Sales"
                    autoFocus
                    className="h-9 w-full rounded-md border border-slate-300 bg-white px-2.5 font-mono text-base sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-1 focus:ring-[#0D6E52]/30"
                  />
                  <p className="mt-1 text-[10px] text-slate-400">
                    No spaces. Letters, numbers, _ or . allowed.
                  </p>
                </div>

                <div>
                  <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                    Range on {activeSheet.name}
                  </label>
                  <input
                    type="text"
                    value={createRangeText}
                    onChange={(e) => {
                      setCreateRangeText(e.target.value);
                      if (createError) setCreateError(null);
                    }}
                    placeholder="A1:D10"
                    className="h-9 w-full rounded-md border border-slate-300 bg-white px-2.5 font-mono text-base sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-1 focus:ring-[#0D6E52]/30"
                  />
                  <p className="mt-1 text-[10px] text-slate-400">
                    {isBlankSelection
                      ? 'Blank area selected — creates starter headers.'
                      : 'First row becomes the table field names.'}
                  </p>
                </div>
              </div>

              {/* Style picker */}
              <div>
                <label className="block text-[11px] font-semibold text-slate-700 mb-1.5">
                  Table style
                </label>
                <div className="flex flex-wrap items-center gap-2">
                  {TABLE_THEME_LIST.map((theme) => {
                    const active = createStyle === theme.id;
                    return (
                      <button
                        key={theme.id}
                        type="button"
                        onClick={() => setCreateStyle(theme.id)}
                        className={`inline-flex items-center gap-1.5 rounded-md border px-2.5 py-1.5 text-xs font-medium transition-colors cursor-pointer ${
                          active
                            ? 'border-[#0D6E52] bg-[#ECFDF5] text-[#065F46]'
                            : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                        }`}
                      >
                        <span
                          className="h-3 w-3 rounded-sm border border-black/10"
                          style={{ backgroundColor: theme.headerBg }}
                        />
                        {theme.label}
                      </button>
                    );
                  })}
                </div>
              </div>

              {/* Options */}
              <div className="flex flex-wrap items-center gap-5 pt-1">
                <label className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={createBanded}
                    onChange={(e) => setCreateBanded(e.target.checked)}
                    className="h-4 w-4 rounded border-slate-300 text-[#0D6E52] accent-[#0D6E52]"
                  />
                  Banded rows
                </label>
                <label className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={createTotals}
                    onChange={(e) => setCreateTotals(e.target.checked)}
                    className="h-4 w-4 rounded border-slate-300 text-[#0D6E52] accent-[#0D6E52]"
                  />
                  Add totals row
                </label>
              </div>

              {createError && (
                <div className="rounded-md border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-700">
                  {createError}
                </div>
              )}

              <div className="flex items-center justify-end gap-2 border-t border-slate-100 pt-3">
                <button
                  type="button"
                  onClick={onClose}
                  className="h-9 sm:h-8 rounded-md border border-slate-200 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  className="h-9 sm:h-8 rounded-md bg-[#0D6E52] px-4 text-xs font-medium text-white hover:bg-[#065F46] transition-colors cursor-pointer"
                >
                  {isBlankSelection ? 'Create Table' : 'Convert to Table'}
                </button>
              </div>
            </form>
          ) : allTables.length === 0 ? (
            <div className="py-10 text-center">
              <div className="mx-auto mb-3 flex h-10 w-10 items-center justify-center rounded-full bg-slate-100 text-slate-400">
                <Table2 className="h-5 w-5" />
              </div>
              <p className="text-sm font-medium text-slate-700">No tables in this workbook yet</p>
              <p className="mt-1 text-xs text-slate-500">
                Select a range with headers or pick a blank cell to create a named table.
              </p>
              <button
                type="button"
                onClick={() => setTab('create')}
                className="mt-4 inline-flex h-8 items-center gap-1.5 rounded-md bg-[#0D6E52] px-3 text-xs font-medium text-white hover:bg-[#065F46] cursor-pointer"
              >
                <Plus className="h-3.5 w-3.5" />
                Create your first table
              </button>
            </div>
          ) : (
            <div className="grid grid-cols-1 sm:grid-cols-[180px_1fr] gap-4">
              {/* Table list */}
              <div className="space-y-1 border-b sm:border-b-0 sm:border-r border-slate-200 pb-3 sm:pb-0 sm:pr-3">
                <div className="text-[11px] font-semibold text-slate-500 uppercase tracking-wide mb-1.5">
                  All Tables
                </div>
                {allTables.map(({ table, sheet }) => {
                  const isSel = selectedEntry?.table.id === table.id;
                  return (
                    <button
                      key={table.id}
                      type="button"
                      onClick={() => setSelectedTableId(table.id)}
                      className={`flex w-full flex-col rounded-md px-2.5 py-2 text-left transition-colors cursor-pointer ${
                        isSel
                          ? 'bg-[#ECFDF5] text-[#065F46]'
                          : 'text-slate-700 hover:bg-slate-100'
                      }`}
                    >
                      <span className="font-mono text-xs font-semibold truncate">{table.name}</span>
                      <span className="text-[10px] text-slate-500 truncate">
                        {sheet.name} · {formatRangeA1(table.range)}
                      </span>
                    </button>
                  );
                })}
              </div>

              {/* Selected table details */}
              {selectedEntry && (
                <form onSubmit={handleSaveEdit} className="space-y-3.5 min-w-0">
                  <div className="flex items-center justify-between gap-2">
                    <span className="text-[11px] font-medium text-slate-500">
                      On sheet <strong className="text-slate-700">{selectedEntry.sheet.name}</strong>
                      {selectedDataBounds && (
                        <>
                          {' '}
                          · {selectedDataBounds.hasDataRows ? selectedDataBounds.maxRow - selectedDataBounds.minRow + 1 : 0} data rows
                        </>
                      )}
                    </span>
                    <button
                      type="button"
                      onClick={() => {
                        onJumpToTable(selectedEntry.sheet.id, selectedEntry.table.range);
                        onClose();
                      }}
                      className="text-[11px] font-medium text-[#0D6E52] hover:underline cursor-pointer"
                    >
                      Go to table
                    </button>
                  </div>

                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                    <div>
                      <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                        Table name
                      </label>
                      <input
                        type="text"
                        value={editName}
                        onChange={(e) => {
                          setEditName(e.target.value);
                          if (editError) setEditError(null);
                        }}
                        className="h-9 w-full rounded-md border border-slate-300 bg-white px-2.5 font-mono text-base sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-1 focus:ring-[#0D6E52]/30"
                      />
                    </div>
                    <div>
                      <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                        Range
                      </label>
                      <input
                        type="text"
                        value={editRangeText}
                        onChange={(e) => {
                          setEditRangeText(e.target.value);
                          if (editError) setEditError(null);
                        }}
                        className="h-9 w-full rounded-md border border-slate-300 bg-white px-2.5 font-mono text-base sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-1 focus:ring-[#0D6E52]/30"
                      />
                    </div>
                  </div>

                  {/* Style swatches */}
                  <div className="flex flex-wrap items-center gap-1.5">
                    {TABLE_THEME_LIST.map((theme) => (
                      <button
                        key={theme.id}
                        type="button"
                        onClick={() => setEditStyle(theme.id)}
                        className={`inline-flex h-7 items-center gap-1 rounded-md border px-2 text-[11px] font-medium cursor-pointer ${
                          editStyle === theme.id
                            ? 'border-[#0D6E52] bg-[#ECFDF5] text-[#065F46]'
                            : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-50'
                        }`}
                      >
                        <span
                          className="h-2.5 w-2.5 rounded-sm border border-black/10"
                          style={{ backgroundColor: theme.headerBg }}
                        />
                        {theme.label}
                      </button>
                    ))}
                  </div>

                  <div className="flex flex-wrap items-center gap-4">
                    <label className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={editBanded}
                        onChange={(e) => setEditBanded(e.target.checked)}
                        className="h-4 w-4 rounded border-slate-300 accent-[#0D6E52]"
                      />
                      Banded rows
                    </label>
                    <label className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={editTotals}
                        onChange={(e) => setEditTotals(e.target.checked)}
                        className="h-4 w-4 rounded border-slate-300 accent-[#0D6E52]"
                      />
                      Totals row
                    </label>
                  </div>

                  {/* Field reference list */}
                  <div className="rounded-lg border border-slate-200 bg-slate-50/70 p-2.5">
                    <div className="flex items-center justify-between mb-1.5">
                      <span className="text-[11px] font-semibold text-slate-600">
                        Field references (click to copy)
                      </span>
                      <button
                        type="button"
                        onClick={() => handleCopy(selectedEntry.table.name)}
                        className="inline-flex items-center gap-1 rounded px-1.5 py-0.5 font-mono text-[10px] font-medium text-[#0D6E52] hover:bg-[#D1FAE5] cursor-pointer"
                      >
                        {copiedRef === selectedEntry.table.name ? (
                          <Check className="h-3 w-3" />
                        ) : (
                          <Copy className="h-3 w-3" />
                        )}
                        {selectedEntry.table.name}
                      </button>
                    </div>
                    <div className="max-h-36 overflow-y-auto space-y-1 grid-scroll">
                      {selectedFields.map((field) => {
                        const refText = formatStructuredRef(editName.trim() || selectedEntry.table.name, field.name);
                        const isCopied = copiedRef === refText;
                        return (
                          <button
                            key={field.col}
                            type="button"
                            onClick={() => handleCopy(refText)}
                            className="flex w-full items-center justify-between rounded bg-white px-2 py-1 text-left border border-slate-200/80 hover:border-[#0D6E52]/50 hover:bg-[#ECFDF5] transition-colors cursor-pointer"
                          >
                            <span className="font-mono text-[11px] text-slate-800 truncate">
                              {refText}
                            </span>
                            {isCopied ? (
                              <Check className="h-3 w-3 shrink-0 text-[#0D6E52]" />
                            ) : (
                              <Copy className="h-3 w-3 shrink-0 text-slate-400" />
                            )}
                          </button>
                        );
                      })}
                    </div>
                  </div>

                  {editError && (
                    <div className="rounded-md border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-700">
                      {editError}
                    </div>
                  )}

                  <div className="flex flex-wrap items-center justify-between gap-2 border-t border-slate-100 pt-3">
                    <button
                      type="button"
                      onClick={() => {
                        onConvertToRange(selectedEntry.sheet.id, selectedEntry.table.id);
                        onClose();
                      }}
                      className="inline-flex h-8 items-center gap-1.5 rounded-md border border-red-200 bg-white px-2.5 text-xs font-medium text-red-600 hover:bg-red-50 cursor-pointer"
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                      Convert to Range
                    </button>
                    <div className="flex items-center gap-2">
                      <button
                        type="button"
                        onClick={onClose}
                        className="h-8 rounded-md border border-slate-200 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                      >
                        Cancel
                      </button>
                      <button
                        type="submit"
                        className="h-8 rounded-md bg-[#0D6E52] px-4 text-xs font-medium text-white hover:bg-[#065F46] cursor-pointer"
                      >
                        Save Changes
                      </button>
                    </div>
                  </div>
                </form>
              )}
            </div>
          )}
        </div>
      </div>
    </div>
  );
};
