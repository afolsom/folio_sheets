import { Check, Crosshair, Grid3x3, Table2, X } from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import type { DashCellRangeDraftSnapshot } from '../spreadsheet/rangePicker';
import {
  formatRangeA1,
  getAllWorkbookTables,
  parseA1RangeInput,
} from '../spreadsheet/tableUtils';
import type {
  DashboardCellRange,
  EvalValue,
  NormalizedRange,
  WorkbookData,
} from '../spreadsheet/types';
import { DashboardCellRangeCard } from './DashboardCellRangeCard';

interface DashboardCellRangeModalProps {
  open: boolean;
  mode: 'create' | 'edit';
  workbook: WorkbookData;
  evalCache: Map<string, Record<string, EvalValue>>;
  initialCellRange?: DashboardCellRange | null;
  restoredDraft?: DashCellRangeDraftSnapshot | null;
  onStartRangePick?: (
    initialSheetId: string,
    initialRange: NormalizedRange,
    snapshot: Omit<DashCellRangeDraftSnapshot, 'mode' | 'slotIndex' | 'widgetId'>,
  ) => void;
  onSave: (cellRange: DashboardCellRange) => void;
  onClose: () => void;
}

const EMPTY_EVAL: Record<string, EvalValue> = {};

export const DashboardCellRangeModal: React.FC<DashboardCellRangeModalProps> = ({
  open,
  mode,
  workbook,
  evalCache,
  initialCellRange,
  restoredDraft = null,
  onStartRangePick,
  onSave,
  onClose,
}) => {
  const dataSheets = useMemo(
    () => workbook.sheets.filter((s) => !s.dashboard),
    [workbook.sheets],
  );
  const allTables = useMemo(
    () => getAllWorkbookTables(workbook).filter((t) => !t.sheet.dashboard),
    [workbook],
  );

  const [sourceKind, setSourceKind] = useState<'table' | 'range'>('range');
  const [selectedTableId, setSelectedTableId] = useState<string>('');
  const [sourceSheetId, setSourceSheetId] = useState<string>('');
  const [rangeText, setRangeText] = useState<string>('A1:D10');
  const [rangeError, setRangeError] = useState<string | null>(null);
  const [title, setTitle] = useState<string>('');
  const [titleEdited, setTitleEdited] = useState<boolean>(false);
  const [showGridlines, setShowGridlines] = useState<boolean>(true);
  const [showGridHeaders, setShowGridHeaders] = useState<boolean>(false);
  const [fitWidth, setFitWidth] = useState<boolean>(true);

  const wasOpenRef = useRef(false);
  const initKeyRef = useRef<string>('');

  useEffect(() => {
    if (!open) {
      wasOpenRef.current = false;
      initKeyRef.current = '';
      return;
    }
    const nextKey = `${mode}:${initialCellRange?.sourceSheetId ?? ''}:${initialCellRange?.sourceTableId ?? ''}:${initialCellRange ? formatRangeA1(initialCellRange.range) : ''}:${initialCellRange?.title ?? ''}:${restoredDraft ? `r_${restoredDraft.sourceSheetId}_${restoredDraft.rangeText}` : ''}`;
    if (wasOpenRef.current && initKeyRef.current === nextKey) return;
    wasOpenRef.current = true;
    initKeyRef.current = nextKey;
    setRangeError(null);

    if (restoredDraft) {
      setSourceKind(restoredDraft.sourceKind);
      setSelectedTableId(restoredDraft.selectedTableId);
      setSourceSheetId(restoredDraft.sourceSheetId);
      setRangeText(restoredDraft.rangeText);
      setTitle(restoredDraft.title);
      setTitleEdited(restoredDraft.titleEdited);
      setShowGridlines(restoredDraft.showGridlines);
      setShowGridHeaders(restoredDraft.showGridHeaders);
      setFitWidth(restoredDraft.fitWidth);
      return;
    }

    if (mode === 'edit' && initialCellRange) {
      const matchedTable = initialCellRange.sourceTableId
        ? allTables.find((t) => t.table.id === initialCellRange.sourceTableId)
        : undefined;
      setTitle(initialCellRange.title);
      setTitleEdited(true);
      setShowGridlines(initialCellRange.showGridlines !== false);
      setShowGridHeaders(Boolean(initialCellRange.showGridHeaders));
      setFitWidth(initialCellRange.fitWidth !== false);

      if (matchedTable) {
        setSourceKind('table');
        setSelectedTableId(matchedTable.table.id);
        setSourceSheetId(matchedTable.sheet.id);
        setRangeText(formatRangeA1(matchedTable.table.range));
      } else {
        setSourceKind('range');
        setSelectedTableId(allTables[0]?.table.id ?? '');
        setSourceSheetId(
          dataSheets.find((s) => s.id === initialCellRange.sourceSheetId)?.id ??
            dataSheets[0]?.id ??
            '',
        );
        setRangeText(formatRangeA1(initialCellRange.range));
      }
      return;
    }

    // Create mode: prefer first structured table if available, otherwise A1:D10 on first sheet
    setTitleEdited(false);
    setShowGridlines(true);
    setShowGridHeaders(false);
    setFitWidth(true);

    const firstSheet = dataSheets[0];
    const firstTable = allTables[0];
    if (firstTable) {
      setSourceKind('table');
      setSelectedTableId(firstTable.table.id);
      setSourceSheetId(firstTable.sheet.id);
      setRangeText(formatRangeA1(firstTable.table.range));
      setTitle(firstTable.table.name);
    } else if (firstSheet) {
      const defaultRange: NormalizedRange = {
        minRow: 0,
        maxRow: Math.min(9, Math.max(0, firstSheet.rowCount - 1)),
        minCol: 0,
        maxCol: Math.min(3, Math.max(0, firstSheet.colCount - 1)),
      };
      const label = formatRangeA1(defaultRange);
      setSourceKind('range');
      setSelectedTableId('');
      setSourceSheetId(firstSheet.id);
      setRangeText(label);
      setTitle(`${firstSheet.name} ${label}`);
    } else {
      setSourceKind('range');
      setSelectedTableId('');
      setSourceSheetId('');
      setRangeText('A1:D10');
      setTitle('Cell Range');
    }
  }, [open, mode, initialCellRange, restoredDraft, allTables, dataSheets]);

  const handleStartPick = () => {
    if (!onStartRangePick || dataSheets.length === 0) return;
    const targetSheet =
      sourceKind === 'table'
        ? allTables.find((t) => t.table.id === selectedTableId)?.sheet ?? dataSheets[0]
        : dataSheets.find((s) => s.id === sourceSheetId) ?? dataSheets[0];
    const tableRange =
      sourceKind === 'table'
        ? allTables.find((t) => t.table.id === selectedTableId)?.table.range
        : undefined;
    const initialRange =
      tableRange ??
      parseA1RangeInput(rangeText) ?? { minRow: 0, maxRow: 9, minCol: 0, maxCol: 3 };
    onStartRangePick(targetSheet.id, initialRange, {
      sourceKind: 'range',
      selectedTableId,
      sourceSheetId: targetSheet.id,
      rangeText,
      title,
      titleEdited,
      showGridlines,
      showGridHeaders,
      fitWidth,
      initialCellRange: initialCellRange ?? null,
    });
  };

  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        onClose();
      }
    };
    document.addEventListener('keydown', onKeyDown, true);
    return () => document.removeEventListener('keydown', onKeyDown, true);
  }, [open, onClose]);

  const activeTableEntry = useMemo(
    () =>
      sourceKind === 'table'
        ? allTables.find((t) => t.table.id === selectedTableId) ?? null
        : null,
    [sourceKind, allTables, selectedTableId],
  );

  const effectiveSheet = useMemo(() => {
    if (activeTableEntry) return activeTableEntry.sheet;
    return dataSheets.find((s) => s.id === sourceSheetId) ?? dataSheets[0] ?? null;
  }, [activeTableEntry, dataSheets, sourceSheetId]);

  const parsedRange = useMemo<NormalizedRange | null>(() => {
    if (activeTableEntry) return activeTableEntry.table.range;
    return parseA1RangeInput(rangeText);
  }, [activeTableEntry, rangeText]);

  const previewCellRange = useMemo<DashboardCellRange | null>(() => {
    if (!effectiveSheet || !parsedRange) return null;
    return {
      title: title.trim() || `${effectiveSheet.name} ${formatRangeA1(parsedRange)}`,
      sourceSheetId: effectiveSheet.id,
      sourceTableId: activeTableEntry?.table.id,
      range: parsedRange,
      showGridlines,
      showGridHeaders,
      fitWidth,
    };
  }, [effectiveSheet, parsedRange, title, activeTableEntry, showGridlines, showGridHeaders, fitWidth]);

  if (!open) return null;

  const handleRangeChange = (nextText: string) => {
    setRangeText(nextText);
    const parsed = parseA1RangeInput(nextText);
    setRangeError(parsed ? null : 'Enter a valid range like A1:D10 or B2:F15.');
    if (parsed && !titleEdited && effectiveSheet) {
      setTitle(`${effectiveSheet.name} ${formatRangeA1(parsed)}`);
    }
  };

  const handleSelectTable = (tableId: string) => {
    setSelectedTableId(tableId);
    const found = allTables.find((t) => t.table.id === tableId);
    if (found) {
      setSourceSheetId(found.sheet.id);
      setRangeText(formatRangeA1(found.table.range));
      setRangeError(null);
      if (!titleEdited) setTitle(found.table.name);
    }
  };

  const handleSelectSheet = (sheetId: string) => {
    setSourceSheetId(sheetId);
    const s = dataSheets.find((item) => item.id === sheetId);
    if (s && parsedRange && !titleEdited) {
      setTitle(`${s.name} ${formatRangeA1(parsedRange)}`);
    }
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!effectiveSheet) return;
    if (!parsedRange) {
      setRangeError('Enter a valid range like A1:D10 or B2:F15.');
      return;
    }
    const finalRange: NormalizedRange = {
      minRow: Math.max(0, Math.min(effectiveSheet.rowCount - 1, parsedRange.minRow)),
      maxRow: Math.max(0, Math.min(effectiveSheet.rowCount - 1, parsedRange.maxRow)),
      minCol: Math.max(0, Math.min(effectiveSheet.colCount - 1, parsedRange.minCol)),
      maxCol: Math.max(0, Math.min(effectiveSheet.colCount - 1, parsedRange.maxCol)),
    };
    onSave({
      title: title.trim() || (activeTableEntry ? activeTableEntry.table.name : `${effectiveSheet.name} ${formatRangeA1(finalRange)}`),
      sourceSheetId: effectiveSheet.id,
      sourceTableId: activeTableEntry?.table.id,
      range: finalRange,
      showGridlines,
      showGridHeaders,
      fitWidth,
    });
    onClose();
  };

  const evalValues = effectiveSheet ? (evalCache.get(effectiveSheet.id) ?? EMPTY_EVAL) : EMPTY_EVAL;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 backdrop-blur-[1px] p-4"
      onClick={onClose}
      role="dialog"
      aria-modal="true"
      aria-labelledby="dashboard-cell-range-modal-title"
    >
      <form
        onSubmit={handleSubmit}
        onClick={(e) => e.stopPropagation()}
        className="flex w-full max-w-4xl max-h-[90vh] flex-col rounded-2xl border border-slate-200 bg-white shadow-2xl overflow-hidden"
      >
        {/* Header */}
        <div className="flex items-center justify-between border-b border-slate-200 px-5 py-3.5 shrink-0">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#065F46]">
              <Grid3x3 className="h-4 w-4" />
            </div>
            <div className="min-w-0">
              <h2
                id="dashboard-cell-range-modal-title"
                className="text-sm font-semibold text-slate-900"
              >
                {mode === 'edit' ? 'Edit cell range' : 'Add cell range to dashboard'}
              </h2>
              <p className="text-[11px] text-slate-500">
                Displays live values with source cell colors, fonts, borders, and merges
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="inline-flex h-7 w-7 items-center justify-center rounded-md text-slate-400 hover:bg-slate-100 hover:text-slate-700 cursor-pointer"
            aria-label="Close modal"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Body */}
        <div className="flex flex-1 min-h-0 flex-col md:flex-row overflow-hidden">
          {/* Controls Column */}
          <div className="w-full md:w-72 shrink-0 border-b md:border-b-0 md:border-r border-slate-200 bg-slate-50/70 p-4 space-y-4 overflow-y-auto">
            {/* Title */}
            <div className="space-y-1.5">
              <label className="block text-[11px] font-bold uppercase tracking-wider text-slate-500">
                Card title
              </label>
              <input
                type="text"
                value={title}
                onChange={(e) => {
                  setTitle(e.target.value);
                  setTitleEdited(true);
                }}
                placeholder="Summary table…"
                className="w-full h-8 rounded-lg border border-slate-300 bg-white px-2.5 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
              />
            </div>

            {/* Source Kind Toggle */}
            <div className="space-y-1.5">
              <span className="block text-[11px] font-bold uppercase tracking-wider text-slate-500">
                Source
              </span>
              <div className="grid grid-cols-2 gap-1 rounded-lg border border-slate-200 bg-slate-100 p-0.5">
                <button
                  type="button"
                  onClick={() => {
                    setSourceKind('range');
                    setRangeError(null);
                  }}
                  className={`inline-flex h-7 items-center justify-center gap-1 rounded-md text-xs font-medium cursor-pointer ${
                    sourceKind === 'range'
                      ? 'bg-white text-[#065F46] shadow-xs border border-slate-200'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  <Grid3x3 className="h-3.5 w-3.5" />
                  Cell range
                </button>
                <button
                  type="button"
                  disabled={allTables.length === 0}
                  onClick={() => {
                    setSourceKind('table');
                    if (!selectedTableId && allTables[0]) {
                      handleSelectTable(allTables[0].table.id);
                    }
                    setRangeError(null);
                  }}
                  className={`inline-flex h-7 items-center justify-center gap-1 rounded-md text-xs font-medium cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed ${
                    sourceKind === 'table'
                      ? 'bg-white text-[#065F46] shadow-xs border border-slate-200'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  <Table2 className="h-3.5 w-3.5" />
                  Table
                </button>
              </div>
            </div>

            {sourceKind === 'table' && allTables.length > 0 ? (
              <div className="space-y-1.5">
                <label className="block text-[11px] font-medium text-slate-600">
                  Structured table
                </label>
                <select
                  value={selectedTableId}
                  onChange={(e) => handleSelectTable(e.target.value)}
                  className="w-full h-8 rounded-lg border border-slate-300 bg-white px-2 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none cursor-pointer"
                >
                  {allTables.map((t) => (
                    <option key={t.table.id} value={t.table.id}>
                      {t.table.name} ({t.sheet.name} · {formatRangeA1(t.table.range)})
                    </option>
                  ))}
                </select>
                <p className="text-[10px] text-slate-500">
                  Automatically updates when rows or columns are added to the table.
                </p>
              </div>
            ) : (
              <div className="space-y-3">
                <div className="space-y-1.5">
                  <label className="block text-[11px] font-medium text-slate-600">Sheet</label>
                  <select
                    value={sourceSheetId}
                    onChange={(e) => handleSelectSheet(e.target.value)}
                    className="w-full h-8 rounded-lg border border-slate-300 bg-white px-2 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none cursor-pointer"
                  >
                    {dataSheets.map((s) => (
                      <option key={s.id} value={s.id}>
                        {s.name}
                      </option>
                    ))}
                  </select>
                </div>

                <div className="space-y-1.5">
                  <div className="flex items-center justify-between">
                    <label className="block text-[11px] font-medium text-slate-600">
                      Range (A1 notation)
                    </label>
                    {onStartRangePick && dataSheets.length > 0 && (
                      <button
                        type="button"
                        onClick={handleStartPick}
                        className="inline-flex items-center gap-1 text-[11px] font-medium text-[#0D6E52] hover:underline cursor-pointer whitespace-nowrap"
                      >
                        <Crosshair className="h-3 w-3" />
                        Pick on sheet
                      </button>
                    )}
                  </div>
                  <div className="flex items-center gap-1.5">
                    <input
                      type="text"
                      value={rangeText}
                      onChange={(e) => handleRangeChange(e.target.value)}
                      placeholder="A1:D10"
                      className={`min-w-0 flex-1 h-8 rounded-lg border bg-white px-2.5 text-xs font-mono text-slate-900 focus:outline-none ${
                        rangeError
                          ? 'border-red-400 focus:border-red-500'
                          : 'border-slate-300 focus:border-[#0D6E52]'
                      }`}
                    />
                    {onStartRangePick && dataSheets.length > 0 && (
                      <button
                        type="button"
                        onClick={handleStartPick}
                        className="inline-flex h-8 w-8 shrink-0 items-center justify-center rounded-lg border border-slate-300 bg-white text-slate-600 hover:border-[#0D6E52] hover:bg-[#ECFDF5] hover:text-[#0D6E52] cursor-pointer transition-colors"
                        title="Select range on sheet"
                        aria-label="Select range on sheet"
                      >
                        <Crosshair className="h-3.5 w-3.5" />
                      </button>
                    )}
                  </div>
                  {rangeError ? (
                    <p className="text-[10px] text-red-600">{rangeError}</p>
                  ) : (
                    parsedRange && (
                      <p className="text-[10px] text-slate-500">
                        {parsedRange.maxRow - parsedRange.minRow + 1} rows ×{' '}
                        {parsedRange.maxCol - parsedRange.minCol + 1} columns
                      </p>
                    )
                  )}
                </div>
              </div>
            )}

            {/* Display Options */}
            <div className="space-y-2 border-t border-slate-200 pt-3">
              <span className="block text-[11px] font-bold uppercase tracking-wider text-slate-500">
                Display options
              </span>
              <label className="flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
                <input
                  type="checkbox"
                  checked={showGridlines}
                  onChange={(e) => setShowGridlines(e.target.checked)}
                  className="h-3.5 w-3.5 rounded border-slate-300 accent-[#0D6E52]"
                />
                Show faint cell gridlines
              </label>
              <label className="flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
                <input
                  type="checkbox"
                  checked={showGridHeaders}
                  onChange={(e) => setShowGridHeaders(e.target.checked)}
                  className="h-3.5 w-3.5 rounded border-slate-300 accent-[#0D6E52]"
                />
                Show row &amp; column headers (A, 1)
              </label>
              <label className="flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
                <input
                  type="checkbox"
                  checked={fitWidth}
                  onChange={(e) => setFitWidth(e.target.checked)}
                  className="h-3.5 w-3.5 rounded border-slate-300 accent-[#0D6E52]"
                />
                Fit columns to card width
              </label>
            </div>
          </div>

          {/* Live Preview */}
          <div className="flex-1 min-w-0 min-h-[240px] flex flex-col bg-slate-50 p-4 overflow-hidden">
            <div className="mb-2 flex items-center justify-between text-[11px] font-bold uppercase tracking-wider text-slate-500 shrink-0">
              <span>Live preview</span>
              {effectiveSheet && parsedRange && (
                <span className="font-mono font-normal normal-case text-slate-400">
                  {effectiveSheet.name}!{formatRangeA1(parsedRange)}
                </span>
              )}
            </div>
            <div className="flex-1 min-h-0 rounded-xl border border-slate-200 bg-white shadow-xs overflow-hidden flex flex-col">
              {effectiveSheet && previewCellRange ? (
                <DashboardCellRangeCard
                  sheet={effectiveSheet}
                  cellRange={previewCellRange}
                  evalValues={evalValues}
                />
              ) : (
                <div className="flex h-full items-center justify-center p-6 text-xs text-slate-400">
                  Enter a valid sheet and cell range to preview.
                </div>
              )}
            </div>
          </div>
        </div>

        {/* Footer */}
        <div className="flex items-center justify-end gap-2 border-t border-slate-200 bg-slate-50 px-5 py-3 shrink-0">
          <button
            type="button"
            onClick={onClose}
            className="h-8 rounded-lg border border-slate-300 bg-white px-3.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
          >
            Cancel
          </button>
          <button
            type="submit"
            disabled={!effectiveSheet || !parsedRange}
            className="inline-flex h-8 items-center gap-1.5 rounded-lg bg-[#0D6E52] px-4 text-xs font-semibold text-white hover:bg-[#0A5842] disabled:opacity-45 disabled:cursor-not-allowed cursor-pointer"
          >
            <Check className="h-3.5 w-3.5" />
            {mode === 'edit' ? 'Save changes' : 'Add to dashboard'}
          </button>
        </div>
      </form>
    </div>
  );
};
