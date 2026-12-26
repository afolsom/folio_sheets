import { AlertCircle, Check, Crosshair, Grid3x3, MapPin, Table2, TableProperties, X } from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  NEW_SHEET_DEST_ID,
  checkPivotDestinationOverlap,
  resolvePivotSource,
  suggestPivotAnchor,
  suggestPivotCopyAnchor,
} from '../spreadsheet/pivotTableUtils';
import type { PivotModalDraftSnapshot, RangePickKind } from '../spreadsheet/rangePicker';
import {
  formatRangeA1,
  getAllWorkbookTables,
  getTableDataBounds,
  parseA1CellInput,
  parseA1RangeInput,
} from '../spreadsheet/tableUtils';
import type {
  CellAddress,
  NormalizedRange,
  PivotSource,
  SheetData,
  SheetPivotTable,
  WorkbookData,
} from '../spreadsheet/types';

export { NEW_SHEET_DEST_ID };

interface PivotTableModalProps {
  open: boolean;
  mode: 'create' | 'change-source' | 'move' | 'copy';
  workbook: WorkbookData;
  activeSheet: SheetData;
  defaultRange: NormalizedRange | null;
  defaultSelection: NormalizedRange | null;
  defaultTableId?: string | null;
  editingPivot?: SheetPivotTable | null;
  editingPivotSheetId?: string | null;
  /** When true in create mode, creates a dashboard-owned pivot without placing cells on a worksheet */
  hideDestination?: boolean;
  /** Optional restored draft snapshot after returning from visual range/cell picking */
  restoredDraft?: PivotModalDraftSnapshot | null;
  /** Launch visual floating range/cell picker on the live workbook grid */
  onStartRangePick?: (
    target: 'pivot-source' | 'pivot-dest',
    kind: RangePickKind,
    label: string,
    initialSheetId: string,
    initialRange: NormalizedRange,
    snapshot: PivotModalDraftSnapshot,
  ) => void;
  onClose: () => void;
  onCreatePivot: (
    name: string,
    source: PivotSource,
    destSheetId: string,
    anchor: CellAddress,
  ) => void;
  onChangeSource: (pivotId: string, source: PivotSource) => void;
  onMovePivot: (pivotId: string, destSheetId: string, anchor: CellAddress) => void;
  onCopyPivot?: (
    pivotId: string,
    name: string,
    destSheetId: string,
    anchor: CellAddress,
  ) => void;
}

export const PivotTableModal: React.FC<PivotTableModalProps> = ({
  open,
  mode,
  workbook,
  activeSheet,
  defaultRange,
  defaultSelection,
  defaultTableId,
  editingPivot,
  editingPivotSheetId,
  hideDestination = false,
  restoredDraft = null,
  onStartRangePick,
  onClose,
  onCreatePivot,
  onChangeSource,
  onMovePivot,
  onCopyPivot,
}) => {
  const allTables = useMemo(
    () => (open ? getAllWorkbookTables(workbook).filter((t) => !t.sheet.dashboard) : []),
    // eslint-disable-next-line react-hooks/exhaustive-deps -- workbook.sheets carries table state
    [open, workbook.sheets],
  );
  const sheets = useMemo(
    () => (open ? workbook.sheets.filter((s) => !s.dashboard) : []),
    [open, workbook.sheets],
  );
  const showDestination = mode !== 'change-source' && !hideDestination;

  const [name, setName] = useState('');
  const [sourceKind, setSourceKind] = useState<'table' | 'range'>('table');
  const [selectedTableId, setSelectedTableId] = useState<string>('');
  const [selectedSheetId, setSelectedSheetId] = useState<string>('');
  const [rangeInput, setRangeInput] = useState<string>('A1:D20');
  const [hasHeaders, setHasHeaders] = useState<boolean>(true);
  const [destSheetId, setDestSheetId] = useState<string>('');
  const [anchorInput, setAnchorInput] = useState<string>('A1');
  const [error, setError] = useState<string | null>(null);
  const initKeyRef = useRef<string | null>(null);
  const lastRestoredDraftRef = useRef<PivotModalDraftSnapshot | null>(null);

  useEffect(() => {
    if (!open) {
      initKeyRef.current = null;
      lastRestoredDraftRef.current = null;
      return;
    }

    if (restoredDraft && lastRestoredDraftRef.current !== restoredDraft) {
      lastRestoredDraftRef.current = restoredDraft;
      initKeyRef.current = `restored:${mode}:${editingPivot?.id ?? ''}`;
      setError(null);
      setName(restoredDraft.name);
      setSourceKind(restoredDraft.sourceKind);
      setSelectedTableId(restoredDraft.selectedTableId);
      setSelectedSheetId(restoredDraft.selectedSheetId);
      setRangeInput(restoredDraft.rangeInput);
      setHasHeaders(restoredDraft.hasHeaders);
      setDestSheetId(restoredDraft.destSheetId);
      setAnchorInput(restoredDraft.anchorInput);
      return;
    }

    const nextKey = `${mode}:${editingPivot?.id ?? ''}:${editingPivotSheetId ?? ''}:${defaultTableId ?? ''}:${hideDestination ? '1' : '0'}`;
    if (initKeyRef.current === nextKey) return;
    initKeyRef.current = nextKey;
    setError(null);

    if (mode === 'move' && editingPivot) {
      setName(editingPivot.name);
      setDestSheetId(editingPivotSheetId || activeSheet.id);
      setAnchorInput(
        formatRangeA1({
          minRow: editingPivot.anchor.row,
          maxRow: editingPivot.anchor.row,
          minCol: editingPivot.anchor.col,
          maxCol: editingPivot.anchor.col,
        }),
      );
      return;
    }

    if (mode === 'copy' && editingPivot) {
      const targetSheetId = editingPivotSheetId || activeSheet.id;
      const targetSheet = sheets.find((s) => s.id === targetSheetId) ?? activeSheet;
      const safeAnchor = suggestPivotCopyAnchor(targetSheet, editingPivot);
      setName(`${editingPivot.name} (Copy)`);
      setDestSheetId(targetSheet.id);
      setAnchorInput(
        formatRangeA1({
          minRow: safeAnchor.row,
          maxRow: safeAnchor.row,
          minCol: safeAnchor.col,
          maxCol: safeAnchor.col,
        }),
      );
      return;
    }

    if (mode === 'change-source' && editingPivot) {
      setName(editingPivot.name);
      if (editingPivot.source.kind === 'table') {
        const src = editingPivot.source;
        const exists = allTables.find((t) => t.table.id === src.tableId);
        if (exists) {
          setSourceKind('table');
          setSelectedTableId(exists.table.id);
        } else if (allTables.length > 0) {
          setSourceKind('table');
          setSelectedTableId(allTables[0].table.id);
        } else {
          setSourceKind('range');
        }
        setSelectedSheetId(
          sheets.find((s) => s.id === src.sheetId)?.id ?? sheets[0].id,
        );
        setRangeInput('A1:D20');
        setHasHeaders(true);
      } else {
        setSourceKind('range');
        setSelectedTableId(allTables[0]?.table.id ?? '');
        setSelectedSheetId(
          sheets.find((s) => s.id === editingPivot.source.sheetId)?.id ?? sheets[0].id,
        );
        setRangeInput(formatRangeA1(editingPivot.source.range));
        setHasHeaders(editingPivot.source.hasHeaders);
      }
      return;
    }

    // Create mode defaults
    const matchedTable = defaultTableId
      ? allTables.find((t) => t.table.id === defaultTableId)
      : undefined;

    const fallbackSourceSheet = sheets.find((s) => s.id === activeSheet.id) ?? sheets[0];
    if (matchedTable) {
      setSourceKind('table');
      setSelectedTableId(matchedTable.table.id);
      setName(`Pivot - ${matchedTable.table.name}`);
    } else if (
      allTables.length > 0 &&
      (!defaultRange ||
        (defaultRange.maxRow === defaultRange.minRow &&
          defaultRange.maxCol === defaultRange.minCol))
    ) {
      setSourceKind('table');
      setSelectedTableId(allTables[0].table.id);
      setName(`Pivot - ${allTables[0].table.name}`);
    } else {
      setSourceKind(allTables.length > 0 && defaultTableId ? 'table' : 'range');
      setSelectedTableId(allTables[0]?.table.id ?? '');
      setName(`Pivot - ${fallbackSourceSheet?.name ?? activeSheet.name}`);
    }

    setSelectedSheetId(fallbackSourceSheet?.id ?? '');
    setRangeInput(defaultRange ? formatRangeA1(defaultRange) : 'A1:D20');
    setHasHeaders(true);

    // Default destination to current sheet at a smart empty cell!
    setDestSheetId(fallbackSourceSheet?.id ?? activeSheet.id);
    const suggested = suggestPivotAnchor(
      fallbackSourceSheet ?? activeSheet,
      defaultSelection,
      matchedTable?.table ?? null,
    );
    setAnchorInput(
      formatRangeA1({
        minRow: suggested.row,
        maxRow: suggested.row,
        minCol: suggested.col,
        maxCol: suggested.col,
      }),
    );
  }, [
    open,
    mode,
    editingPivot,
    editingPivotSheetId,
    allTables,
    sheets,
    activeSheet,
    defaultRange,
    defaultSelection,
    defaultTableId,
    hideDestination,
    restoredDraft,
  ]);

  const buildSnapshot = (): PivotModalDraftSnapshot => ({
    mode,
    editingPivot: editingPivot ?? null,
    editingPivotSheetId: editingPivotSheetId ?? null,
    defaultTableId: defaultTableId ?? null,
    name,
    sourceKind,
    selectedTableId,
    selectedSheetId,
    rangeInput,
    hasHeaders,
    destSheetId,
    anchorInput,
    hideDestination,
  });

  const triggerSourcePick = () => {
    if (!onStartRangePick || sheets.length === 0) return;
    const initSheetId = sheets.some((s) => s.id === selectedSheetId)
      ? selectedSheetId
      : sheets[0].id;
    const parsed = parseA1RangeInput(rangeInput);
    const initRange: NormalizedRange = parsed ?? {
      minRow: 0,
      maxRow: 9,
      minCol: 0,
      maxCol: 3,
    };
    onStartRangePick(
      'pivot-source',
      'range',
      'Pick pivot source range',
      initSheetId,
      initRange,
      { ...buildSnapshot(), sourceKind: 'range', selectedSheetId: initSheetId },
    );
  };

  const triggerDestPick = () => {
    if (!onStartRangePick || sheets.length === 0) return;
    const initSheetId =
      destSheetId && destSheetId !== NEW_SHEET_DEST_ID && sheets.some((s) => s.id === destSheetId)
        ? destSheetId
        : sheets.find((s) => s.id === activeSheet.id)?.id ?? sheets[0].id;
    const parsed = parseA1CellInput(anchorInput);
    const initCell: NormalizedRange = parsed
      ? { minRow: parsed.row, maxRow: parsed.row, minCol: parsed.col, maxCol: parsed.col }
      : { minRow: 0, maxRow: 0, minCol: 0, maxCol: 0 };
    onStartRangePick(
      'pivot-dest',
      'cell',
      'Pick pivot starting cell',
      initSheetId,
      initCell,
      { ...buildSnapshot(), destSheetId: initSheetId },
    );
  };

  const candidateSource = useMemo<PivotSource | null>(() => {
    if (mode === 'move' || mode === 'copy') return null;
    if (sourceKind === 'table') {
      const entry = allTables.find((t) => t.table.id === selectedTableId);
      if (!entry) return null;
      return {
        kind: 'table',
        sheetId: entry.sheet.id,
        tableId: entry.table.id,
        tableName: entry.table.name,
      };
    }
    const parsed = parseA1RangeInput(rangeInput);
    if (!parsed || !selectedSheetId) return null;
    return {
      kind: 'range',
      sheetId: selectedSheetId,
      range: parsed,
      hasHeaders,
    };
  }, [mode, sourceKind, allTables, selectedTableId, selectedSheetId, rangeInput, hasHeaders]);

  const preview = useMemo(() => {
    if (!open || mode === 'move' || mode === 'copy' || !candidateSource) return null;
    return resolvePivotSource(candidateSource, workbook);
  }, [open, mode, candidateSource, workbook]);

  const parsedAnchor = useMemo<CellAddress | null>(() => {
    if (!showDestination) return null;
    if (destSheetId === NEW_SHEET_DEST_ID) return { row: 0, col: 0 };
    return parseA1CellInput(anchorInput);
  }, [showDestination, destSheetId, anchorInput]);

  const destOverlap = useMemo(() => {
    if (!showDestination || !parsedAnchor || destSheetId === NEW_SHEET_DEST_ID) {
      return null;
    }
    const destSheet = sheets.find((s) => s.id === destSheetId);
    if (!destSheet) return null;
    return checkPivotDestinationOverlap(
      destSheet,
      parsedAnchor,
      mode === 'move' ? editingPivot?.id : undefined,
      (mode === 'move' || mode === 'copy') && editingPivot?.lastBounds
        ? {
            minRow: parsedAnchor.row,
            maxRow:
              parsedAnchor.row + (editingPivot.lastBounds.maxRow - editingPivot.lastBounds.minRow),
            minCol: parsedAnchor.col,
            maxCol:
              parsedAnchor.col + (editingPivot.lastBounds.maxCol - editingPivot.lastBounds.minCol),
          }
        : undefined,
    );
  }, [showDestination, mode, parsedAnchor, destSheetId, sheets, editingPivot]);

  const fieldDiff = useMemo(() => {
    if (mode !== 'change-source' || !editingPivot || !preview || preview.isMissing) {
      return null;
    }
    const available = new Set(preview.fields.map((f) => f.toLowerCase()));
    const referenced = new Set<string>([
      ...editingPivot.rows,
      ...editingPivot.columns,
      ...editingPivot.filters.map((f) => f.field),
      ...editingPivot.values
        .filter((v) => v.kind !== 'calculated')
        .map((v) => v.field),
    ]);
    const missing: string[] = [];
    referenced.forEach((f) => {
      if (!available.has(f.toLowerCase())) missing.push(f);
    });
    return { missing };
  }, [mode, editingPivot, preview]);

  if (!open) return null;

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();

    if (mode === 'move') {
      if (!editingPivot || !parsedAnchor) {
        setError('Enter a valid starting cell (e.g. G1 or B15).');
        return;
      }
      if (destOverlap?.overlapsPivot) {
        setError(`Destination overlaps pivot table "${destOverlap.overlapsPivot.name}". Pick an empty cell.`);
        return;
      }
      onMovePivot(editingPivot.id, destSheetId, parsedAnchor);
      onClose();
      return;
    }

    if (mode === 'copy') {
      if (!editingPivot || !parsedAnchor || !onCopyPivot) {
        setError('Enter a valid starting cell (e.g. G1 or B15).');
        return;
      }
      if (destOverlap?.overlapsPivot) {
        setError(`Destination overlaps pivot table "${destOverlap.overlapsPivot.name}". Pick an empty cell.`);
        return;
      }
      const trimmed = name.trim() || `${editingPivot.name} (Copy)`;
      onCopyPivot(editingPivot.id, trimmed, destSheetId, parsedAnchor);
      onClose();
      return;
    }

    if (!candidateSource) {
      setError(
        sourceKind === 'table'
          ? 'Select a structured table as the data source.'
          : 'Enter a valid A1 cell range (e.g. A1:E50).',
      );
      return;
    }
    if (preview?.isMissing) {
      setError(preview.missingReason ?? 'Selected data source could not be found.');
      return;
    }

    if (mode === 'create') {
      const trimmed = name.trim() || 'Pivot Table';
      if (hideDestination) {
        onCreatePivot(trimmed, candidateSource, '', { row: 0, col: 0 });
      } else {
        if (!parsedAnchor) {
          setError('Enter a valid starting cell (e.g. G1 or A25).');
          return;
        }
        if (destOverlap?.overlapsPivot) {
          setError(`Destination overlaps pivot table "${destOverlap.overlapsPivot.name}". Pick a different cell.`);
          return;
        }
        onCreatePivot(trimmed, candidateSource, destSheetId, parsedAnchor);
      }
    } else if (editingPivot) {
      onChangeSource(editingPivot.id, candidateSource);
    }
    onClose();
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 p-3 sm:p-4 backdrop-blur-[1px]"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <form
        onSubmit={handleSubmit}
        className="w-full max-w-lg rounded-xl border border-slate-200 bg-white shadow-2xl overflow-hidden flex flex-col max-h-[90vh]"
      >
        <div className="flex items-center justify-between border-b border-slate-200 px-5 py-3.5 shrink-0">
          <div className="flex items-center gap-2.5">
            <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#065F46]">
              <TableProperties className="h-4 w-4" />
            </div>
            <div>
              <h2 className="text-sm font-semibold text-slate-900">
                {mode === 'create'
                  ? hideDestination
                    ? 'New Dashboard Pivot Table'
                    : 'Create Pivot Table'
                  : mode === 'move'
                    ? 'Move Pivot Table'
                    : mode === 'copy'
                      ? 'Copy & Paste Pivot Table'
                      : 'Change Pivot Data Source'}
              </h2>
              <p className="text-[11px] text-slate-500">
                {mode === 'create'
                  ? hideDestination
                    ? 'Lives directly on this dashboard — nothing is added to your worksheets.'
                    : 'Populates live worksheet cells so you can chart or reference results.'
                  : mode === 'move'
                    ? `Choose a new starting cell for "${editingPivot?.name ?? 'Pivot Table'}".`
                    : mode === 'copy'
                      ? 'Keeps source, rows, columns, filters, values, and calculated fields.'
                      : `Updating source for "${editingPivot?.name ?? 'Pivot Table'}".`}
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded-md p-1.5 text-slate-400 hover:bg-slate-100 hover:text-slate-700 cursor-pointer"
            aria-label="Close"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="p-5 space-y-4 overflow-y-auto">
          {(mode === 'create' || mode === 'copy') && (
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                {mode === 'copy' ? 'New pivot table name' : 'Pivot table name'}
              </label>
              <input
                type="text"
                value={name}
                onChange={(e) => setName(e.target.value)}
                placeholder="e.g. Sales Summary"
                className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-2 focus:ring-[#0D6E52]/20"
                autoFocus
              />
            </div>
          )}

          {/* Data source section (create & change-source) */}
          {mode !== 'move' && mode !== 'copy' && (
            <>
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-2">
                  Data source type
                </label>
                <div className="grid grid-cols-2 gap-2">
                  <button
                    type="button"
                    onClick={() => {
                      setSourceKind('table');
                      setError(null);
                      if (!selectedTableId && allTables.length > 0) {
                        setSelectedTableId(allTables[0].table.id);
                      }
                    }}
                    disabled={allTables.length === 0}
                    className={`flex items-start gap-2.5 rounded-lg border p-3 text-left transition-colors ${
                      sourceKind === 'table'
                        ? 'border-[#0D6E52] bg-[#ECFDF5] text-[#065F46]'
                        : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                    } ${allTables.length === 0 ? 'opacity-50 cursor-not-allowed' : 'cursor-pointer'}`}
                  >
                    <Table2 className="h-4 w-4 mt-0.5 shrink-0" />
                    <div>
                      <div className="text-xs font-semibold">Structured table</div>
                      <div className="text-[11px] opacity-80 leading-snug mt-0.5">
                        Auto-includes new rows &amp; columns
                      </div>
                    </div>
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      setSourceKind('range');
                      setError(null);
                    }}
                    className={`flex items-start gap-2.5 rounded-lg border p-3 text-left transition-colors cursor-pointer ${
                      sourceKind === 'range'
                        ? 'border-[#0D6E52] bg-[#ECFDF5] text-[#065F46]'
                        : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                    }`}
                  >
                    <Grid3x3 className="h-4 w-4 mt-0.5 shrink-0" />
                    <div>
                      <div className="text-xs font-semibold">Cell range</div>
                      <div className="text-[11px] opacity-80 leading-snug mt-0.5">
                        Fixed A1 range on any sheet
                      </div>
                    </div>
                  </button>
                </div>
              </div>

              {sourceKind === 'table' ? (
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1.5">
                    Choose table
                  </label>
                  {allTables.length === 0 ? (
                    <div className="rounded-lg border border-dashed border-slate-300 bg-slate-50 px-3 py-4 text-center text-xs text-slate-500">
                      No structured tables yet. Pick a cell range instead.
                    </div>
                  ) : (
                    <div className="space-y-1.5 max-h-40 overflow-y-auto pr-0.5">
                      {allTables.map(({ table, sheet }) => {
                        const bounds = getTableDataBounds(table);
                        const rowCount = bounds.hasDataRows ? bounds.maxRow - bounds.minRow + 1 : 0;
                        const colCount = table.range.maxCol - table.range.minCol + 1;
                        const selected = table.id === selectedTableId;
                        return (
                          <button
                            key={table.id}
                            type="button"
                            onClick={() => {
                              setSelectedTableId(table.id);
                              setError(null);
                              if (mode === 'create' && (!name.trim() || name.startsWith('Pivot - '))) {
                                setName(`Pivot - ${table.name}`);
                              }
                            }}
                            className={`flex w-full items-center justify-between rounded-lg border px-3 py-2 text-left transition-colors cursor-pointer ${
                              selected
                                ? 'border-[#0D6E52] bg-[#ECFDF5] text-[#065F46]'
                                : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                            }`}
                          >
                            <div className="min-w-0">
                              <div className="flex items-center gap-1.5 text-xs font-semibold truncate">
                                <Table2 className="h-3.5 w-3.5 shrink-0" />
                                <span>{table.name}</span>
                              </div>
                              <div className="text-[11px] opacity-75 mt-0.5">
                                {sheet.name} · {formatRangeA1(table.range)} · {rowCount} rows × {colCount} cols
                              </div>
                            </div>
                            {selected && <Check className="h-4 w-4 shrink-0 ml-2" />}
                          </button>
                        );
                      })}
                    </div>
                  )}
                </div>
              ) : (
                <div className="space-y-2.5">
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                    <div>
                      <label className="block text-xs font-medium text-slate-700 mb-1">
                        Source sheet
                      </label>
                      <select
                        value={selectedSheetId}
                        onChange={(e) => {
                          setSelectedSheetId(e.target.value);
                          setError(null);
                        }}
                        className="w-full rounded-lg border border-slate-200 bg-white px-2.5 py-2 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-2 focus:ring-[#0D6E52]/20"
                      >
                        {sheets.map((s) => (
                          <option key={s.id} value={s.id}>
                            {s.name}
                          </option>
                        ))}
                      </select>
                    </div>
                    <div>
                      <div className="flex items-center justify-between mb-1">
                        <label className="block text-xs font-medium text-slate-700">
                          Cell range (A1)
                        </label>
                        {onStartRangePick && sheets.length > 0 && (
                          <button
                            type="button"
                            onClick={triggerSourcePick}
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
                          value={rangeInput}
                          onChange={(e) => {
                            setRangeInput(e.target.value);
                            setError(null);
                          }}
                          placeholder="e.g. A1:F100"
                          className="min-w-0 flex-1 rounded-lg border border-slate-200 bg-white px-2.5 py-2 font-mono text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-2 focus:ring-[#0D6E52]/20"
                        />
                        {onStartRangePick && sheets.length > 0 && (
                          <button
                            type="button"
                            onClick={triggerSourcePick}
                            className="inline-flex h-[34px] w-[34px] shrink-0 items-center justify-center rounded-lg border border-slate-200 bg-white text-slate-600 hover:border-[#0D6E52] hover:bg-[#ECFDF5] hover:text-[#0D6E52] cursor-pointer transition-colors"
                            title="Select source range on sheet"
                            aria-label="Select source range on sheet"
                          >
                            <Crosshair className="h-3.5 w-3.5" />
                          </button>
                        )}
                      </div>
                    </div>
                  </div>
                  <label className="flex items-center gap-2 text-xs text-slate-700 cursor-pointer select-none">
                    <input
                      type="checkbox"
                      checked={hasHeaders}
                      onChange={(e) => setHasHeaders(e.target.checked)}
                      className="h-3.5 w-3.5 rounded border-slate-300 text-[#0D6E52] focus:ring-[#0D6E52]"
                    />
                    First row contains column headers
                  </label>
                </div>
              )}

              {preview && !preview.isMissing && (
                <div className="rounded-lg border border-slate-200 bg-slate-50 px-3 py-2 text-[11px] flex items-center justify-between gap-2">
                  <span className="font-medium text-slate-700 truncate">
                    {preview.fields.length} fields · {preview.totalRowCount} data rows
                  </span>
                  {preview.isTable && (
                    <span className="inline-flex items-center gap-1 rounded-full bg-[#ECFDF5] px-2 py-0.5 text-[10px] font-medium text-[#065F46] shrink-0">
                      <span className="h-1.5 w-1.5 rounded-full bg-[#0D6E52]" />
                      Auto-expands
                    </span>
                  )}
                </div>
              )}
            </>
          )}

          {/* Destination section (create & move on worksheet only) */}
          {showDestination && (
            <div className="rounded-lg border border-slate-200 bg-slate-50 p-3.5 space-y-3">
              <div className="flex items-center gap-1.5 text-xs font-semibold text-slate-800">
                <MapPin className="h-3.5 w-3.5 text-[#0D6E52]" />
                Destination (where the pivot starts)
              </div>
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                <div>
                  <label className="block text-[11px] font-medium text-slate-600 mb-1">
                    Worksheet tab
                  </label>
                  <select
                    value={destSheetId}
                    onChange={(e) => {
                      setDestSheetId(e.target.value);
                      setError(null);
                    }}
                    className="w-full rounded-lg border border-slate-200 bg-white px-2.5 py-2 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-2 focus:ring-[#0D6E52]/20"
                  >
                    {sheets.map((s) => (
                      <option key={s.id} value={s.id}>
                        {s.name}
                      </option>
                    ))}
                    <option value={NEW_SHEET_DEST_ID}>+ New worksheet tab</option>
                  </select>
                </div>
                <div>
                  <label className="block text-[11px] font-medium text-slate-600 mb-1">
                    Starting cell
                  </label>
                  <div className="flex items-center gap-1.5">
                    <input
                      type="text"
                      value={destSheetId === NEW_SHEET_DEST_ID ? 'A1' : anchorInput}
                      disabled={destSheetId === NEW_SHEET_DEST_ID}
                      onChange={(e) => {
                        setAnchorInput(e.target.value.toUpperCase());
                        setError(null);
                      }}
                      placeholder="e.g. G1"
                      className="min-w-0 flex-1 rounded-lg border border-slate-200 bg-white px-2.5 py-2 font-mono text-xs text-slate-900 disabled:opacity-50 focus:border-[#0D6E52] focus:outline-none focus:ring-2 focus:ring-[#0D6E52]/20"
                    />
                    {onStartRangePick && sheets.length > 0 && (
                      <button
                        type="button"
                        onClick={triggerDestPick}
                        className="inline-flex h-[34px] w-[34px] shrink-0 items-center justify-center rounded-lg border border-slate-200 bg-white text-slate-600 hover:border-[#0D6E52] hover:bg-[#ECFDF5] hover:text-[#0D6E52] cursor-pointer transition-colors"
                        title="Select destination cell on sheet"
                        aria-label="Select destination cell on sheet"
                      >
                        <Crosshair className="h-3.5 w-3.5" />
                      </button>
                    )}
                  </div>
                </div>
              </div>
              {destOverlap?.overlapsPivot && (
                <div className="flex items-start gap-2 rounded-md border border-red-200 bg-red-50 px-2.5 py-2 text-[11px] text-red-700">
                  <AlertCircle className="h-3.5 w-3.5 mt-0.5 shrink-0" />
                  <span>
                    Overlaps pivot table &ldquo;{destOverlap.overlapsPivot.name}&rdquo;. Choose a different starting cell.
                  </span>
                </div>
              )}
              {!destOverlap?.overlapsPivot && destOverlap?.hasExistingData && (
                <div className="flex items-start gap-2 rounded-md border border-amber-200 bg-amber-50 px-2.5 py-2 text-[11px] text-amber-800">
                  <AlertCircle className="h-3.5 w-3.5 mt-0.5 shrink-0" />
                  <span>
                    Some cells at this destination already contain data and will be overwritten by pivot results.
                  </span>
                </div>
              )}
            </div>
          )}

          {fieldDiff && fieldDiff.missing.length > 0 && (
            <div className="flex items-start gap-2 rounded-lg border border-amber-200 bg-amber-50 px-3 py-2.5 text-[11px] text-amber-800">
              <AlertCircle className="h-3.5 w-3.5 mt-0.5 shrink-0" />
              <div>
                <span className="font-semibold">Some fields aren&apos;t in the new source:</span>{' '}
                {fieldDiff.missing.join(', ')}. They&apos;ll stay flagged until you remove them.
              </div>
            </div>
          )}

          {error && (
            <div className="flex items-center gap-2 rounded-lg border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-700">
              <AlertCircle className="h-3.5 w-3.5 shrink-0" />
              <span>{error}</span>
            </div>
          )}
        </div>

        <div className="flex items-center justify-end gap-2 border-t border-slate-200 bg-slate-50 px-5 py-3 shrink-0">
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
          >
            Cancel
          </button>
          <button
            type="submit"
            disabled={
              (mode !== 'move' && mode !== 'copy' && (!candidateSource || Boolean(preview?.isMissing))) ||
              (showDestination && (!parsedAnchor || Boolean(destOverlap?.overlapsPivot)))
            }
            className="rounded-lg bg-[#0D6E52] px-4 py-2 text-xs font-semibold text-white hover:bg-[#0A5842] disabled:opacity-50 disabled:cursor-not-allowed cursor-pointer"
          >
            {mode === 'create'
              ? hideDestination
                ? 'Add Pivot & Configure'
                : 'Place Pivot Table'
              : mode === 'move'
                ? 'Move Pivot Table'
                : mode === 'copy'
                  ? 'Paste Pivot Table'
                  : 'Update Source'}
          </button>
        </div>
      </form>
    </div>
  );
};
