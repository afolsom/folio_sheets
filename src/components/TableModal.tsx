import {
  Calculator,
  Check,
  ChevronDownSquare,
  Columns3,
  Copy,
  Database,
  ListPlus,
  Plus,
  Table2,
  Trash2,
  X,
} from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import { findDropdownById, getDropdownColorPreset } from '../spreadsheet/dropdownUtils';
import { cellKey, shiftFormula } from '../spreadsheet/formulaEngine';
import {
  TABLE_THEME_LIST,
  detectNewTableRange,
  findCalculatedFieldTemplate,
  findOverlappingTable,
  formatRangeA1,
  formatStructuredRef,
  formatThisRowRef,
  getDistinctFieldValues,
  getTableColumnDropdown,
  getTableColumnFields,
  getTableDataBounds,
  isTableColumnCalculated,
  parseA1CellInput,
  parseA1RangeInput,
  resolveCalculatedFieldFormula,
  suggestTableName,
  validateTableName,
} from '../spreadsheet/tableUtils';
import type {
  CellDropdown,
  EvalValue,
  NormalizedRange,
  SheetData,
  SheetTable,
  TableCalculatedField,
  TableMetric,
  TableStyleId,
  WorkbookData,
} from '../spreadsheet/types';
import { TableMetricsPanel } from './TableMetricsPanel';

export type TableModalMode = 'create' | 'add-row' | 'add-field' | 'metrics' | 'manage';

export interface TableModalProps {
  open: boolean;
  initialMode: TableModalMode;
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
    customFields?: string[];
    initialDataRows?: number;
    openAddRowAfter?: boolean;
  }) => void;
  onAddTableRow: (
    sheetId: string,
    tableId: string,
    values: Record<number, string>,
    keepModalOpen?: boolean,
  ) => void;
  onAddTableField: (
    sheetId: string,
    tableId: string,
    fieldName: string,
    defaultValue?: string,
    opts?: { isCalculated?: boolean; formula?: string },
  ) => void;
  onUpdateTable: (
    sheetId: string,
    tableId: string,
    updates: {
      name?: string;
      range?: NormalizedRange;
      bandedRows?: boolean;
      showTotalsRow?: boolean;
      style?: TableStyleId;
      calculatedFields?: Record<number, TableCalculatedField>;
      metrics?: TableMetric[];
    },
  ) => void;
  onApplyCalculatedFormula?: (
    sheetId: string,
    tableId: string,
    col: number,
    formula: string,
    baseRow?: number,
  ) => void;
  onConvertToRange: (sheetId: string, tableId: string) => void;
  onJumpToTable: (sheetId: string, range: NormalizedRange) => void;
  onCopyText: (text: string, label: string) => void;
  onSendToSqlite?: (tableId: string) => void;
  onSetTableColumnDropdown?: (
    sheetId: string,
    tableId: string,
    col: number,
    dropdownId: string | null,
  ) => void;
  onCreateTableColumnDropdown?: (
    sheetId: string,
    tableId: string,
    col: number,
    name: string,
    options: string[],
  ) => string | null;
  customFormCount?: number;
  onOpenCustomForms?: () => void;
}

const CUSTOM_OPTION_VALUE = '__foliogrid_custom_value__';

function colIndexToA1(row: number, col: number): string {
  let result = '';
  let n = col;
  while (n >= 0) {
    result = String.fromCharCode((n % 26) + 65) + result;
    n = Math.floor(n / 26) - 1;
  }
  return `${result}${row + 1}`;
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
  onAddTableRow,
  onAddTableField,
  onUpdateTable,
  onApplyCalculatedFormula,
  onConvertToRange,
  onJumpToTable,
  onCopyText,
  onSendToSqlite,
  onSetTableColumnDropdown,
  onCreateTableColumnDropdown,
  customFormCount = 0,
  onOpenCustomForms,
}) => {
  const [tab, setTab] = useState<TableModalMode>(initialMode);
  const [selectedTableId, setSelectedTableId] = useState<string | null>(initialTableId ?? null);

  // Create form state
  const detected = useMemo(
    () => detectNewTableRange(activeSheet, selection),
    // Re-detect only when modal opens or selection changes
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [open, activeSheet.id, selection.minRow, selection.maxRow, selection.minCol, selection.maxCol],
  );
  const [createSubMode, setCreateSubMode] = useState<'form' | 'convert'>('form');
  const [createName, setCreateName] = useState('');
  const [createRangeText, setCreateRangeText] = useState('');
  const [createStartCell, setCreateStartCell] = useState('A1');
  const [createFields, setCreateFields] = useState<string[]>(['Name', 'Category', 'Amount']);
  const [newCreateFieldText, setNewCreateFieldText] = useState('');
  const [createInitialRows, setCreateInitialRows] = useState('1');
  const [createOpenAddRow, setCreateOpenAddRow] = useState(true);
  const [createBanded, setCreateBanded] = useState(true);
  const [createTotals, setCreateTotals] = useState(false);
  const [createStyle, setCreateStyle] = useState<TableStyleId>('emerald');
  const [createError, setCreateError] = useState<string | null>(null);

  // Add Row form state
  const [rowValues, setRowValues] = useState<Record<number, string>>({});
  const [customTextModeCols, setCustomTextModeCols] = useState<Record<number, boolean>>({});
  const [dropdownConfigCol, setDropdownConfigCol] = useState<number | null>(null);
  const [creatingDropdownForCol, setCreatingDropdownForCol] = useState<number | null>(null);
  const [newDropdownName, setNewDropdownName] = useState('');
  const [newDropdownOptionsText, setNewDropdownOptionsText] = useState('');
  const [keepOpenAfterRow, setKeepOpenAfterRow] = useState(true);
  const [rowError, setRowError] = useState<string | null>(null);
  const [rowFeedback, setRowFeedback] = useState<string | null>(null);
  const rowFeedbackTimerRef = useRef<number | null>(null);
  const firstRowInputRef = useRef<HTMLInputElement | HTMLSelectElement | null>(null);

  // Add Field form state
  const [newFieldName, setNewFieldName] = useState('');
  const [newFieldDefault, setNewFieldDefault] = useState('');
  const [newFieldIsCalculated, setNewFieldIsCalculated] = useState(false);
  const [newFieldFormula, setNewFieldFormula] = useState('');
  const [fieldError, setFieldError] = useState<string | null>(null);
  const [fieldFeedback, setFieldFeedback] = useState<string | null>(null);
  const fieldFeedbackTimerRef = useRef<number | null>(null);
  const fieldNameInputRef = useRef<HTMLInputElement | null>(null);

  // Edit / Manage form state
  const [editName, setEditName] = useState('');
  const [editRangeText, setEditRangeText] = useState('');
  const [editBanded, setEditBanded] = useState(true);
  const [editTotals, setEditTotals] = useState(false);
  const [editStyle, setEditStyle] = useState<TableStyleId>('emerald');
  const [editCalculatedFields, setEditCalculatedFields] = useState<Record<number, TableCalculatedField>>({});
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

  // Reset modal state on open or when caller explicitly redirects mode/tableId
  useEffect(() => {
    if (!open) return;
    const hasTables = allTables.length > 0;
    const resolvedTab: TableModalMode =
      (initialMode === 'manage' ||
        initialMode === 'add-row' ||
        initialMode === 'add-field' ||
        initialMode === 'metrics') &&
      hasTables
        ? initialMode
        : initialMode === 'create'
          ? 'create'
          : hasTables
            ? 'add-row'
            : 'create';

    setTab(resolvedTab);
    setSelectedTableId(initialTableId ?? allTables[0]?.table.id ?? null);
    setCreateSubMode(detected.isBlankTemplate ? 'form' : 'convert');
    setCreateName(suggestTableName(workbook));
    setCreateRangeText(formatRangeA1(detected.range));
    setCreateStartCell(colIndexToA1(selection.minRow, selection.minCol));
    setCreateFields(['Name', 'Category', 'Amount']);
    setNewCreateFieldText('');
    setCreateInitialRows('1');
    setCreateOpenAddRow(true);
    setCreateBanded(true);
    setCreateTotals(false);
    setCreateStyle('emerald');
    setCreateError(null);
    setRowValues({});
    setCustomTextModeCols({});
    setDropdownConfigCol(null);
    setCreatingDropdownForCol(null);
    setNewDropdownName('');
    setNewDropdownOptionsText('');
    setRowError(null);
    setRowFeedback(null);
    setNewFieldName('');
    setNewFieldDefault('');
    setNewFieldIsCalculated(false);
    setNewFieldFormula('');
    setFieldError(null);
    setFieldFeedback(null);
    setEditError(null);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [open, initialMode, initialTableId]);

  const copyTimerRef = useRef<number | null>(null);

  // Clear feedback timers on unmount
  useEffect(() => {
    return () => {
      if (rowFeedbackTimerRef.current !== null) window.clearTimeout(rowFeedbackTimerRef.current);
      if (fieldFeedbackTimerRef.current !== null) window.clearTimeout(fieldFeedbackTimerRef.current);
      if (copyTimerRef.current !== null) window.clearTimeout(copyTimerRef.current);
    };
  }, []);

  // Reset entry values when switching selected target table
  useEffect(() => {
    setRowValues({});
    setCustomTextModeCols({});
    setDropdownConfigCol(null);
    setCreatingDropdownForCol(null);
    setNewDropdownName('');
    setNewDropdownOptionsText('');
    setRowError(null);
    setRowFeedback(null);
    setNewFieldIsCalculated(false);
    setNewFieldFormula('');
    setFieldError(null);
    setFieldFeedback(null);
  }, [selectedEntry?.table.id]);

  // Sync edit inputs when selected table properties change
  useEffect(() => {
    if (!selectedEntry) return;
    setEditName(selectedEntry.table.name);
    setEditRangeText(formatRangeA1(selectedEntry.table.range));
    setEditBanded(selectedEntry.table.bandedRows !== false);
    setEditTotals(Boolean(selectedEntry.table.showTotalsRow));
    setEditStyle(selectedEntry.table.style ?? 'emerald');
    setEditCalculatedFields(selectedEntry.table.calculatedFields ? { ...selectedEntry.table.calculatedFields } : {});
    setEditError(null);
  }, [
    selectedEntry?.table.id,
    selectedEntry?.table.name,
    selectedEntry?.table.range,
    selectedEntry?.table.bandedRows,
    selectedEntry?.table.showTotalsRow,
    selectedEntry?.table.style,
    selectedEntry?.table.calculatedFields,
  ]);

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

  const selectedEvaluated =
    selectedEntry && selectedEntry.sheet.id === activeSheet.id ? activeEvaluated : undefined;

  const selectedFields = useMemo(
    () =>
      selectedEntry
        ? getTableColumnFields(selectedEntry.table, selectedEntry.sheet, selectedEvaluated)
        : [],
    [selectedEntry, selectedEvaluated],
  );

  const selectedDataBounds = selectedEntry ? getTableDataBounds(selectedEntry.table) : null;

  const inputFields = useMemo(
    () =>
      selectedEntry
        ? selectedFields.filter((f) => !isTableColumnCalculated(selectedEntry.table, f.col))
        : [],
    [selectedEntry, selectedFields],
  );

  const calculatedFieldsList = useMemo(
    () =>
      selectedEntry
        ? selectedFields.filter((f) => isTableColumnCalculated(selectedEntry.table, f.col))
        : [],
    [selectedEntry, selectedFields],
  );

  const nextInsertRowIndex = useMemo(() => {
    if (!selectedEntry || !selectedDataBounds) return 0;
    const isEmptySingleRow =
      selectedDataBounds.hasDataRows &&
      selectedDataBounds.minRow === selectedDataBounds.maxRow &&
      Array.from(
        { length: selectedDataBounds.maxCol - selectedDataBounds.minCol + 1 },
        (_, i) => selectedDataBounds.minCol + i,
      ).every(
        (col) =>
          (selectedEntry.sheet.cells[cellKey(selectedDataBounds.minRow, col)]?.raw?.trim() ?? '') ===
          '',
      );
    if (isEmptySingleRow) return selectedDataBounds.minRow;
    return selectedEntry.table.showTotalsRow
      ? selectedEntry.table.range.maxRow
      : selectedDataBounds.maxRow + 1;
  }, [selectedEntry, selectedDataBounds]);

  const boundDropdownByCol = useMemo(() => {
    const map: Record<number, CellDropdown> = {};
    if (!selectedEntry || tab !== 'add-row') return map;
    const dropdowns = workbook.dropdowns ?? [];
    if (dropdowns.length === 0) return map;
    for (const field of inputFields) {
      const boundId = getTableColumnDropdown(selectedEntry.table, field.col);
      if (!boundId) continue;
      const found = findDropdownById(dropdowns, boundId);
      if (found) map[field.col] = found;
    }
    return map;
  }, [selectedEntry, tab, inputFields, workbook.dropdowns]);

  const dropdownOptionsByCol = useMemo(() => {
    const map: Record<number, string[]> = {};
    if (!selectedEntry || tab !== 'add-row') return map;
    for (const field of inputFields) {
      const colDropdown = boundDropdownByCol[field.col];
      if (!colDropdown || colDropdown.options.length === 0) continue;
      const seen = new Set<string>();
      const list: string[] = [];
      for (const opt of colDropdown.options) {
        const label = opt.label.trim();
        if (!label) continue;
        const key = label.toLowerCase();
        if (seen.has(key)) continue;
        seen.add(key);
        list.push(label);
      }
      if (list.length > 0) map[field.col] = list;
    }
    return map;
  }, [selectedEntry, tab, inputFields, boundDropdownByCol]);

  if (!open) return null;

  const isBlankSelection =
    detected.isBlankTemplate &&
    createRangeText.trim().toUpperCase() === formatRangeA1(detected.range).toUpperCase();

  const flashRowFeedback = (msg: string) => {
    setRowFeedback(msg);
    if (rowFeedbackTimerRef.current !== null) window.clearTimeout(rowFeedbackTimerRef.current);
    rowFeedbackTimerRef.current = window.setTimeout(() => setRowFeedback(null), 2800);
  };

  const flashFieldFeedback = (msg: string) => {
    setFieldFeedback(msg);
    if (fieldFeedbackTimerRef.current !== null) window.clearTimeout(fieldFeedbackTimerRef.current);
    fieldFeedbackTimerRef.current = window.setTimeout(() => setFieldFeedback(null), 3200);
  };

  const handleCopy = (text: string) => {
    onCopyText(text, text);
    setCopiedRef(text);
    if (copyTimerRef.current !== null) window.clearTimeout(copyTimerRef.current);
    copyTimerRef.current = window.setTimeout(() => setCopiedRef((cur) => (cur === text ? null : cur)), 1400);
  };

  const handleAddCreateField = () => {
    const trimmed = newCreateFieldText.trim();
    if (!trimmed) return;
    if (createFields.some((f) => f.trim().toLowerCase() === trimmed.toLowerCase())) {
      setCreateError(`Field "${trimmed}" is already in the list.`);
      return;
    }
    setCreateError(null);
    setCreateFields((prev) => [...prev, trimmed]);
    setNewCreateFieldText('');
  };

  const handleCreateSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const nameCheck = validateTableName(createName, workbook);
    if (!nameCheck.ok) {
      setCreateError(nameCheck.error);
      return;
    }

    if (createSubMode === 'form') {
      const startPos = parseA1CellInput(createStartCell);
      if (!startPos) {
        setCreateError('Enter a valid starting cell like A1 or C3.');
        return;
      }
      const pendingField = newCreateFieldText.trim();
      const rawFields = pendingField ? [...createFields, pendingField] : [...createFields];
      const cleanedFields = rawFields.map((f) => f.trim()).filter(Boolean);
      if (cleanedFields.length === 0) {
        setCreateError('Add at least one data field for the table.');
        return;
      }
      const seen = new Set<string>();
      for (const f of cleanedFields) {
        const lower = f.toLowerCase();
        if (seen.has(lower)) {
          setCreateError(`Duplicate field name "${f}". Each field must be unique.`);
          return;
        }
        seen.add(lower);
      }
      const initRowsNum = Math.max(1, Math.min(50, parseInt(createInitialRows, 10) || 1));
      const plannedRange: NormalizedRange = {
        minRow: startPos.row,
        minCol: startPos.col,
        maxCol: startPos.col + cleanedFields.length - 1,
        maxRow: startPos.row + initRowsNum + (createTotals ? 1 : 0),
      };
      const overlap = findOverlappingTable(activeSheet.tables, plannedRange);
      if (overlap) {
        setCreateError(
          `Range ${formatRangeA1(plannedRange)} overlaps existing table "${overlap.name}".`,
        );
        return;
      }

      setCreateError(null);
      onCreateTable({
        name: nameCheck.name,
        range: plannedRange,
        hasHeaders: true,
        bandedRows: createBanded,
        showTotalsRow: createTotals,
        style: createStyle,
        seedBlankHeaders: false,
        customFields: cleanedFields,
        initialDataRows: initRowsNum,
        openAddRowAfter: createOpenAddRow,
      });
      if (!createOpenAddRow) {
        onClose();
      }
      return;
    }

    // Convert selection mode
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

  const handleAddRowSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!selectedEntry) return;
    const cleanedValues: Record<number, string> = {};
    let hasAnyValue = false;
    for (const field of inputFields) {
      const val = (rowValues[field.col] ?? '').trim();
      if (val !== '') {
        cleanedValues[field.col] = val;
        hasAnyValue = true;
      }
    }
    if (inputFields.length > 0 && !hasAnyValue) {
      setRowError('Enter at least one field value before adding a row.');
      return;
    }

    setRowError(null);
    onAddTableRow(selectedEntry.sheet.id, selectedEntry.table.id, cleanedValues, keepOpenAfterRow);
    setRowValues({});
    setCustomTextModeCols({});

    if (keepOpenAfterRow) {
      flashRowFeedback(`Added row to "${selectedEntry.table.name}". Ready for the next entry.`);
      window.setTimeout(() => firstRowInputRef.current?.focus(), 0);
    } else {
      onClose();
    }
  };

  const handleAddFieldSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!selectedEntry) return;
    const trimmed = newFieldName.trim();
    if (!trimmed) {
      setFieldError('Enter a name for the new data field.');
      return;
    }
    const duplicate = selectedFields.find((f) => f.key === trimmed.toLowerCase());
    if (duplicate) {
      setFieldError(`"${selectedEntry.table.name}" already has a field named "${duplicate.name}".`);
      return;
    }
    const calcFormula = newFieldFormula.trim();
    if (newFieldIsCalculated && calcFormula !== '' && !calcFormula.startsWith('=')) {
      setFieldError('Calculated field formula must start with "=" (for example: =B2*C2).');
      return;
    }

    setFieldError(null);
    onAddTableField(
      selectedEntry.sheet.id,
      selectedEntry.table.id,
      trimmed,
      newFieldIsCalculated ? undefined : newFieldDefault.trim() || undefined,
      newFieldIsCalculated
        ? { isCalculated: true, formula: calcFormula || undefined }
        : undefined,
    );
    setNewFieldName('');
    setNewFieldDefault('');
    setNewFieldFormula('');
    flashFieldFeedback(
      newFieldIsCalculated
        ? `Added calculated field "${trimmed}" to "${selectedEntry.table.name}".`
        : `Added field "${trimmed}" to "${selectedEntry.table.name}".`,
    );
    window.setTimeout(() => fieldNameInputRef.current?.focus(), 0);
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
    for (const [offStr, cfg] of Object.entries(editCalculatedFields)) {
      const f = cfg?.formula?.trim() ?? '';
      if (f && !f.startsWith('=')) {
        const colName = selectedFields.find((sf) => sf.col === table.range.minCol + Number(offStr))?.name ?? 'field';
        setEditError(`Formula for calculated field "${colName}" must start with "=".`);
        return;
      }
    }
    setEditError(null);
    onUpdateTable(sheet.id, table.id, {
      name: nameCheck.name,
      range: parsed,
      bandedRows: editBanded,
      showTotalsRow: editTotals,
      style: editStyle,
      calculatedFields: editCalculatedFields,
    });
    onClose();
  };

  const renderTableSelector = () => {
    if (!selectedEntry || allTables.length === 0) return null;
    const dataRowCount = selectedDataBounds?.hasDataRows
      ? selectedDataBounds.maxRow - selectedDataBounds.minRow + 1
      : 0;
    return (
      <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-2 rounded-lg border border-slate-200 bg-slate-50/70 p-2.5">
        <div className="flex-1 min-w-0">
          <label className="block text-[11px] font-semibold text-slate-600 mb-1">
            Target table
          </label>
          <select
            value={selectedEntry.table.id}
            onChange={(e) => setSelectedTableId(e.target.value)}
            className="h-9 sm:h-8 w-full rounded-md border border-slate-300 bg-white px-2.5 font-mono text-base sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-1 focus:ring-[#0D6E52]/30"
          >
            {allTables.map(({ table, sheet }) => (
              <option key={table.id} value={table.id}>
                {table.name} ({sheet.name} · {formatRangeA1(table.range)})
              </option>
            ))}
          </select>
        </div>
        <div className="flex items-center justify-between sm:justify-end gap-3 text-[11px] text-slate-500 shrink-0 pb-1">
          <span className="tabular-nums">
            {selectedFields.length} fields · {dataRowCount} rows
          </span>
          {tab === 'add-row' ? (
            <button
              type="button"
              onClick={() => setTab('add-field')}
              className="font-medium text-[#0D6E52] hover:underline whitespace-nowrap cursor-pointer"
            >
              + Add field
            </button>
          ) : (
            <button
              type="button"
              onClick={() => setTab('add-row')}
              className="font-medium text-[#0D6E52] hover:underline whitespace-nowrap cursor-pointer"
            >
              Add row
            </button>
          )}
        </div>
      </div>
    );
  };

  const renderEmptyTablesState = () => (
    <div className="py-10 text-center">
      <div className="mx-auto mb-3 flex h-10 w-10 items-center justify-center rounded-full bg-slate-100 text-slate-400">
        <Table2 className="h-5 w-5" />
      </div>
      <p className="text-sm font-medium text-slate-700">No tables in this workbook yet</p>
      <p className="mt-1 text-xs text-slate-500">
        Create a structured table from a form or convert an existing cell range.
      </p>
      <button
        type="button"
        onClick={() => {
          setCreateSubMode('form');
          setTab('create');
        }}
        className="mt-4 inline-flex h-8 items-center gap-1.5 rounded-md bg-[#0D6E52] px-3 text-xs font-medium text-white hover:bg-[#065F46] cursor-pointer"
      >
        <Plus className="h-3.5 w-3.5" />
        Create your first table
      </button>
    </div>
  );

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
      <div className="flex w-full max-w-[680px] max-h-[88vh] flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-2xl">
        {/* Header */}
        <div className="flex items-center justify-between border-b border-slate-200 px-4 py-3">
          <div className="flex items-center gap-2 min-w-0">
            <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#0D6E52] shrink-0">
              <Table2 className="h-4 w-4" />
            </div>
            <div className="min-w-0">
              <h2 className="text-sm font-semibold text-slate-900 leading-tight">
                Tables &amp; Data Entry
              </h2>
              <p className="text-[11px] text-slate-500 truncate">
                Create tables, add rows or fields via form, and reference{' '}
                <span className="font-mono text-slate-700">Table[Field]</span> in formulas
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
        <div className="flex items-center gap-1 overflow-x-auto border-b border-slate-200 bg-slate-50/80 px-4 pt-2">
          <button
            type="button"
            onClick={() => setTab('add-row')}
            className={`inline-flex shrink-0 items-center gap-1.5 whitespace-nowrap rounded-t-md border-b-2 px-3 py-2 text-xs font-medium transition-colors cursor-pointer ${
              tab === 'add-row'
                ? 'border-[#0D6E52] bg-white text-[#065F46]'
                : 'border-transparent text-slate-600 hover:text-slate-900'
            }`}
          >
            <ListPlus className="h-3.5 w-3.5" />
            Add Row
          </button>
          <button
            type="button"
            onClick={() => setTab('add-field')}
            className={`inline-flex shrink-0 items-center gap-1.5 whitespace-nowrap rounded-t-md border-b-2 px-3 py-2 text-xs font-medium transition-colors cursor-pointer ${
              tab === 'add-field'
                ? 'border-[#0D6E52] bg-white text-[#065F46]'
                : 'border-transparent text-slate-600 hover:text-slate-900'
            }`}
          >
            <Columns3 className="h-3.5 w-3.5" />
            Add Field
          </button>
          <button
            type="button"
            onClick={() => setTab('create')}
            className={`inline-flex shrink-0 items-center gap-1.5 whitespace-nowrap rounded-t-md border-b-2 px-3 py-2 text-xs font-medium transition-colors cursor-pointer ${
              tab === 'create'
                ? 'border-[#0D6E52] bg-white text-[#065F46]'
                : 'border-transparent text-slate-600 hover:text-slate-900'
            }`}
          >
            <Plus className="h-3.5 w-3.5" />
            Create Table
          </button>
          <button
            type="button"
            onClick={() => setTab('metrics')}
            className={`inline-flex shrink-0 items-center gap-1.5 whitespace-nowrap rounded-t-md border-b-2 px-3 py-2 text-xs font-medium transition-colors cursor-pointer ${
              tab === 'metrics'
                ? 'border-[#0D6E52] bg-white text-[#065F46]'
                : 'border-transparent text-slate-600 hover:text-slate-900'
            }`}
          >
            <Calculator className="h-3.5 w-3.5" />
            Metrics
            {selectedEntry && (selectedEntry.table.metrics?.length ?? 0) > 0
              ? ` (${selectedEntry.table.metrics!.length})`
              : ''}
          </button>
          <button
            type="button"
            onClick={() => setTab('manage')}
            className={`inline-flex shrink-0 items-center gap-1.5 whitespace-nowrap rounded-t-md border-b-2 px-3 py-2 text-xs font-medium transition-colors cursor-pointer ${
              tab === 'manage'
                ? 'border-[#0D6E52] bg-white text-[#065F46]'
                : 'border-transparent text-slate-600 hover:text-slate-900'
            }`}
          >
            <Table2 className="h-3.5 w-3.5" />
            Manage ({allTables.length})
          </button>
          {onOpenCustomForms && allTables.length > 0 && (
            <button
              type="button"
              onClick={() => {
                onClose();
                onOpenCustomForms();
              }}
              className="ml-auto mb-1 inline-flex shrink-0 items-center gap-1.5 whitespace-nowrap rounded-md border border-[#0D6E52]/30 bg-[#ECFDF5] px-2.5 py-1 text-[11px] font-medium text-[#065F46] hover:bg-[#D1FAE5] cursor-pointer"
              title="Create or fill multi-table custom data entry forms"
            >
              <ListPlus className="h-3 w-3" />
              Custom Forms{customFormCount > 0 ? ` (${customFormCount})` : ''}
            </button>
          )}
        </div>

        {/* Body */}
        <div className="flex-1 overflow-y-auto p-4 grid-scroll">
          {/* ---------------- TAB: ADD ROW FORM ---------------- */}
          {tab === 'add-row' &&
            (allTables.length === 0 || !selectedEntry ? (
              renderEmptyTablesState()
            ) : (
              <form onSubmit={handleAddRowSubmit} className="space-y-4">
                {renderTableSelector()}

                <div className="space-y-3">
                  {inputFields.length === 0 && (
                    <div className="rounded-lg border border-dashed border-slate-200 bg-slate-50/70 px-3 py-3 text-xs text-slate-600">
                      All fields in <span className="font-mono">{selectedEntry.table.name}</span> are
                      marked as calculated. Adding a row will automatically carry their formulas down.
                    </div>
                  )}
                  {inputFields.map((field, idx) => {
                    const boundDropdown = boundDropdownByCol[field.col];
                    const options = dropdownOptionsByCol[field.col] ?? [];
                    const hasDropdown = Boolean(boundDropdown && options.length > 0);
                    const forceText = Boolean(customTextModeCols[field.col]);
                    const useDropdown = hasDropdown && !forceText;
                    const currentVal = rowValues[field.col] ?? '';
                    const isConfigOpen = dropdownConfigCol === field.col;
                    const isCreating = creatingDropdownForCol === field.col;
                    const canConfigureDropdown = Boolean(
                      onSetTableColumnDropdown || onCreateTableColumnDropdown,
                    );
                    const allDropdowns = workbook.dropdowns ?? [];

                    return (
                      <div key={field.col} className="space-y-1.5">
                        <div className="flex flex-wrap items-center justify-between gap-2">
                          <label
                            htmlFor={`table-row-field-${field.col}`}
                            className="text-xs font-semibold text-slate-700 truncate"
                          >
                            {field.name}
                          </label>
                          <div className="flex items-center gap-2 shrink-0">
                            {canConfigureDropdown && (
                              <button
                                type="button"
                                onClick={() => {
                                  if (isConfigOpen) {
                                    setDropdownConfigCol(null);
                                    setCreatingDropdownForCol(null);
                                  } else {
                                    setDropdownConfigCol(field.col);
                                    setCreatingDropdownForCol(null);
                                    setNewDropdownName(field.name);
                                    setNewDropdownOptionsText('');
                                  }
                                }}
                                className={`inline-flex items-center gap-1 rounded px-1.5 py-0.5 text-[10.5px] font-medium transition-colors cursor-pointer ${
                                  boundDropdown
                                    ? 'bg-[#ECFDF5] text-[#065F46] ring-1 ring-[#A7F3D0] hover:bg-[#D1FAE5]'
                                    : isConfigOpen
                                      ? 'bg-slate-200 text-slate-800'
                                      : 'bg-slate-100 text-slate-600 hover:bg-slate-200/80 hover:text-slate-900'
                                }`}
                                title={
                                  boundDropdown
                                    ? `Dropdown field: ${boundDropdown.name} — click to change or clear`
                                    : 'Set this table field as a dropdown field for all rows'
                                }
                              >
                                <ChevronDownSquare className="h-3 w-3 shrink-0" />
                                <span className="max-w-[110px] truncate">
                                  {boundDropdown ? boundDropdown.name : 'Set as dropdown'}
                                </span>
                              </button>
                            )}
                            {hasDropdown && (
                              <span className="text-[10px] text-slate-400 tabular-nums">
                                {options.length} {options.length === 1 ? 'option' : 'options'}
                              </span>
                            )}
                            {hasDropdown && (
                              <button
                                type="button"
                                onClick={() =>
                                  setCustomTextModeCols((prev) => ({
                                    ...prev,
                                    [field.col]: !prev[field.col],
                                  }))
                                }
                                className="text-[11px] font-medium text-[#0D6E52] hover:underline cursor-pointer"
                              >
                                {useDropdown ? 'Type custom' : 'Use dropdown'}
                              </button>
                            )}
                          </div>
                        </div>

                        {isConfigOpen && canConfigureDropdown && (
                          <div className="rounded-lg border border-slate-200 bg-slate-50/90 p-2.5 space-y-2">
                            <div className="flex items-center justify-between gap-2">
                              <span className="text-[11px] font-semibold text-slate-700">
                                Dropdown field for “{field.name}”
                              </span>
                              <button
                                type="button"
                                onClick={() => {
                                  setDropdownConfigCol(null);
                                  setCreatingDropdownForCol(null);
                                }}
                                className="rounded p-0.5 text-slate-400 hover:bg-slate-200/70 hover:text-slate-700 cursor-pointer"
                                aria-label="Close dropdown field picker"
                              >
                                <X className="h-3 w-3" />
                              </button>
                            </div>
                            <p className="text-[10.5px] text-slate-500">
                              Applies to every row in this column and all future row entries.
                            </p>

                            {!isCreating ? (
                              <div className="space-y-1">
                                <button
                                  type="button"
                                  onClick={() => {
                                    onSetTableColumnDropdown?.(
                                      selectedEntry.sheet.id,
                                      selectedEntry.table.id,
                                      field.col,
                                      null,
                                    );
                                    setDropdownConfigCol(null);
                                  }}
                                  className={`flex w-full items-center justify-between gap-2 rounded-md px-2 py-1.5 text-left text-[11.5px] transition-colors cursor-pointer ${
                                    !boundDropdown
                                      ? 'bg-white font-medium text-[#065F46] ring-1 ring-[#A7F3D0]'
                                      : 'text-slate-600 hover:bg-white'
                                  }`}
                                >
                                  <span>None (regular field)</span>
                                  {!boundDropdown && (
                                    <Check className="h-3.5 w-3.5 text-[#0D6E52]" />
                                  )}
                                </button>

                                {allDropdowns.map((dd) => {
                                  const active = boundDropdown?.id === dd.id;
                                  return (
                                    <button
                                      key={dd.id}
                                      type="button"
                                      onClick={() => {
                                        onSetTableColumnDropdown?.(
                                          selectedEntry.sheet.id,
                                          selectedEntry.table.id,
                                          field.col,
                                          dd.id,
                                        );
                                        setCustomTextModeCols((prev) => ({
                                          ...prev,
                                          [field.col]: false,
                                        }));
                                        setDropdownConfigCol(null);
                                      }}
                                      className={`flex w-full items-center gap-2 rounded-md px-2 py-1.5 text-left text-[11.5px] transition-colors cursor-pointer ${
                                        active
                                          ? 'bg-white font-medium text-[#065F46] ring-1 ring-[#A7F3D0]'
                                          : 'text-slate-700 hover:bg-white'
                                      }`}
                                    >
                                      <span className="flex shrink-0 items-center -space-x-1" aria-hidden="true">
                                        {dd.options.slice(0, 3).map((opt) => (
                                          <span
                                            key={opt.id}
                                            className="h-2.5 w-2.5 rounded-full ring-1 ring-white"
                                            style={{
                                              backgroundColor: getDropdownColorPreset(opt.color).dot,
                                            }}
                                          />
                                        ))}
                                      </span>
                                      <span className="flex-1 min-w-0 truncate">{dd.name}</span>
                                      <span className="text-[10px] text-slate-400 tabular-nums shrink-0">
                                        {dd.options.length}
                                      </span>
                                      {active && (
                                        <Check className="h-3.5 w-3.5 text-[#0D6E52] shrink-0" />
                                      )}
                                    </button>
                                  );
                                })}

                                {onCreateTableColumnDropdown && (
                                  <button
                                    type="button"
                                    onClick={() => {
                                      setCreatingDropdownForCol(field.col);
                                      setNewDropdownName(field.name);
                                      const seedOptions =
                                        options.length > 0
                                          ? options
                                          : getDistinctFieldValues(
                                              selectedEntry.table,
                                              selectedEntry.sheet,
                                              field.col,
                                              selectedEvaluated,
                                            );
                                      setNewDropdownOptionsText(seedOptions.join(', '));
                                    }}
                                    className="flex w-full items-center gap-1.5 rounded-md border border-dashed border-[#0D6E52]/40 bg-white/70 px-2 py-1.5 text-left text-[11.5px] font-medium text-[#0D6E52] hover:bg-[#ECFDF5] cursor-pointer"
                                  >
                                    <Plus className="h-3.5 w-3.5 shrink-0" />
                                    Create new dropdown…
                                  </button>
                                )}
                              </div>
                            ) : (
                              <div className="space-y-2 rounded-md bg-white p-2 ring-1 ring-slate-200">
                                <input
                                  type="text"
                                  value={newDropdownName}
                                  onChange={(e) => setNewDropdownName(e.target.value)}
                                  onKeyDown={(e) => {
                                    if (e.key === 'Enter') {
                                      e.preventDefault();
                                      e.stopPropagation();
                                    }
                                  }}
                                  placeholder="Dropdown name (e.g. Status)"
                                  className="h-8 w-full rounded border border-slate-300 bg-white px-2 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-1 focus:ring-[#0D6E52]/30"
                                />
                                <input
                                  type="text"
                                  value={newDropdownOptionsText}
                                  onChange={(e) => setNewDropdownOptionsText(e.target.value)}
                                  onKeyDown={(e) => {
                                    if (e.key === 'Enter') {
                                      e.preventDefault();
                                      e.stopPropagation();
                                      const parsedOptions = newDropdownOptionsText
                                        .split(',')
                                        .map((s) => s.trim())
                                        .filter(Boolean);
                                      const createdId = onCreateTableColumnDropdown?.(
                                        selectedEntry.sheet.id,
                                        selectedEntry.table.id,
                                        field.col,
                                        newDropdownName.trim() || field.name,
                                        parsedOptions,
                                      );
                                      if (createdId) {
                                        setCustomTextModeCols((prev) => ({
                                          ...prev,
                                          [field.col]: false,
                                        }));
                                        setCreatingDropdownForCol(null);
                                        setDropdownConfigCol(null);
                                      }
                                    }
                                  }}
                                  placeholder="Options separated by commas (e.g. Open, In Progress, Done)"
                                  className="h-8 w-full rounded border border-slate-300 bg-white px-2 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-1 focus:ring-[#0D6E52]/30"
                                />
                                <div className="flex items-center justify-end gap-1.5">
                                  <button
                                    type="button"
                                    onClick={() => setCreatingDropdownForCol(null)}
                                    className="rounded px-2 py-1 text-[11px] font-medium text-slate-600 hover:bg-slate-100 cursor-pointer"
                                  >
                                    Cancel
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => {
                                      const parsedOptions = newDropdownOptionsText
                                        .split(',')
                                        .map((s) => s.trim())
                                        .filter(Boolean);
                                      const createdId = onCreateTableColumnDropdown?.(
                                        selectedEntry.sheet.id,
                                        selectedEntry.table.id,
                                        field.col,
                                        newDropdownName.trim() || field.name,
                                        parsedOptions,
                                      );
                                      if (createdId) {
                                        setCustomTextModeCols((prev) => ({
                                          ...prev,
                                          [field.col]: false,
                                        }));
                                        setCreatingDropdownForCol(null);
                                        setDropdownConfigCol(null);
                                      }
                                    }}
                                    className="rounded bg-[#0D6E52] px-2.5 py-1 text-[11px] font-medium text-white hover:bg-[#095540] cursor-pointer"
                                  >
                                    Create & Apply
                                  </button>
                                </div>
                              </div>
                            )}
                          </div>
                        )}

                        {useDropdown ? (
                          <select
                            id={`table-row-field-${field.col}`}
                            ref={
                              idx === 0
                                ? (el) => {
                                    firstRowInputRef.current = el;
                                  }
                                : undefined
                            }
                            value={currentVal}
                            onChange={(e) => {
                              const val = e.target.value;
                              if (rowError) setRowError(null);
                              if (val === CUSTOM_OPTION_VALUE) {
                                setCustomTextModeCols((prev) => ({
                                  ...prev,
                                  [field.col]: true,
                                }));
                                setRowValues((prev) => ({ ...prev, [field.col]: '' }));
                                return;
                              }
                              setRowValues((prev) => ({ ...prev, [field.col]: val }));
                            }}
                            className="h-9 w-full rounded-md border border-slate-300 bg-white px-2.5 text-base sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-1 focus:ring-[#0D6E52]/30"
                          >
                            <option value="">
                              {`— Select ${boundDropdown?.name ?? field.name} —`}
                            </option>
                            {options.map((opt) => (
                              <option key={opt} value={opt}>
                                {opt}
                              </option>
                            ))}
                            <option value={CUSTOM_OPTION_VALUE}>+ Enter new value…</option>
                          </select>
                        ) : (
                          <input
                            id={`table-row-field-${field.col}`}
                            ref={
                              idx === 0
                                ? (el) => {
                                    firstRowInputRef.current = el;
                                  }
                                : undefined
                            }
                            type="text"
                            value={currentVal}
                            onChange={(e) => {
                              setRowValues((prev) => ({
                                ...prev,
                                [field.col]: e.target.value,
                              }));
                              if (rowError) setRowError(null);
                            }}
                            placeholder={
                              hasDropdown
                                ? `Enter new ${field.name} value…`
                                : `Enter ${field.name}…`
                            }
                            className="h-9 w-full rounded-md border border-slate-300 bg-white px-2.5 text-base sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-1 focus:ring-[#0D6E52]/30"
                          />
                        )}
                      </div>
                    );
                  })}

                  {calculatedFieldsList.length > 0 && (
                    <div className="rounded-lg border border-slate-200 bg-slate-50/75 p-2.5 space-y-1.5">
                      <div className="flex items-center justify-between gap-2">
                        <span className="text-[11px] font-semibold text-slate-600">
                          Auto-calculated fields (row {nextInsertRowIndex + 1})
                        </span>
                        <button
                          type="button"
                          onClick={() => setTab('manage')}
                          className="text-[11px] font-medium text-[#0D6E52] hover:underline cursor-pointer"
                        >
                          Configure
                        </button>
                      </div>
                      <div className="space-y-1">
                        {calculatedFieldsList.map((field) => {
                          const previewFormula = resolveCalculatedFieldFormula(
                            selectedEntry.table,
                            field.col,
                            nextInsertRowIndex,
                            selectedEntry.sheet.cells,
                            shiftFormula,
                          );
                          return (
                            <div
                              key={field.col}
                              className="flex items-center justify-between gap-2 rounded bg-white px-2 py-1.5 border border-slate-200/80"
                            >
                              <span className="flex items-center gap-1.5 min-w-0 text-xs font-medium text-slate-700 truncate">
                                <span className="font-mono text-[10px] font-semibold text-[#0D6E52]">
                                  fx
                                </span>
                                <span className="truncate">{field.name}</span>
                              </span>
                              <span className="font-mono text-[11px] text-slate-500 truncate max-w-[60%]">
                                {previewFormula ?? 'No formula yet'}
                              </span>
                            </div>
                          );
                        })}
                      </div>
                    </div>
                  )}
                </div>

                {rowError && (
                  <div className="rounded-md border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-700">
                    {rowError}
                  </div>
                )}

                {rowFeedback && (
                  <div className="flex items-center gap-1.5 rounded-md border border-[#A7F3D0] bg-[#ECFDF5] px-3 py-2 text-xs text-[#065F46]">
                    <Check className="h-3.5 w-3.5 shrink-0" />
                    <span>{rowFeedback}</span>
                  </div>
                )}

                <div className="flex flex-wrap items-center justify-between gap-3 border-t border-slate-100 pt-3">
                  <label className="inline-flex items-center gap-2 text-xs text-slate-600 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={keepOpenAfterRow}
                      onChange={(e) => setKeepOpenAfterRow(e.target.checked)}
                      className="h-4 w-4 rounded border-slate-300 accent-[#0D6E52]"
                    />
                    Keep open for next entry
                  </label>
                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      onClick={onClose}
                      className="h-9 sm:h-8 rounded-md border border-slate-200 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                    >
                      Close
                    </button>
                    <button
                      type="submit"
                      className="inline-flex h-9 sm:h-8 items-center gap-1.5 rounded-md bg-[#0D6E52] px-4 text-xs font-medium text-white hover:bg-[#065F46] transition-colors cursor-pointer"
                    >
                      <Plus className="h-3.5 w-3.5" />
                      Add Row
                    </button>
                  </div>
                </div>
              </form>
            ))}

          {/* ---------------- TAB: ADD FIELD FORM ---------------- */}
          {tab === 'add-field' &&
            (allTables.length === 0 || !selectedEntry ? (
              renderEmptyTablesState()
            ) : (
              <form onSubmit={handleAddFieldSubmit} className="space-y-4">
                {renderTableSelector()}

                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                  <div>
                    <label
                      htmlFor="table-new-field-name"
                      className="block text-[11px] font-semibold text-slate-700 mb-1"
                    >
                      New field name
                    </label>
                    <input
                      id="table-new-field-name"
                      ref={fieldNameInputRef}
                      type="text"
                      value={newFieldName}
                      onChange={(e) => {
                        setNewFieldName(e.target.value);
                        if (fieldError) setFieldError(null);
                      }}
                      placeholder={newFieldIsCalculated ? 'e.g. Total, Margin, Tax' : 'e.g. Status, Notes, Tax'}
                      autoFocus
                      className="h-9 w-full rounded-md border border-slate-300 bg-white px-2.5 text-base sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-1 focus:ring-[#0D6E52]/30"
                    />
                  </div>
                  {newFieldIsCalculated ? (
                    <div>
                      <label
                        htmlFor="table-new-field-formula"
                        className="block text-[11px] font-semibold text-slate-700 mb-1"
                      >
                        Formula for row{' '}
                        {(selectedDataBounds?.hasDataRows
                          ? selectedDataBounds.minRow
                          : selectedEntry.table.range.minRow + 1) + 1}{' '}
                        (optional)
                      </label>
                      <input
                        id="table-new-field-formula"
                        type="text"
                        value={newFieldFormula}
                        onChange={(e) => {
                          setNewFieldFormula(e.target.value);
                          if (fieldError) setFieldError(null);
                        }}
                        placeholder="e.g. =B2*C2"
                        className="h-9 w-full rounded-md border border-slate-300 bg-white px-2.5 font-mono text-base sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-1 focus:ring-[#0D6E52]/30"
                      />
                    </div>
                  ) : (
                    <div>
                      <label
                        htmlFor="table-new-field-default"
                        className="block text-[11px] font-semibold text-slate-700 mb-1"
                      >
                        Default value for existing rows (optional)
                      </label>
                      <input
                        id="table-new-field-default"
                        type="text"
                        value={newFieldDefault}
                        onChange={(e) => setNewFieldDefault(e.target.value)}
                        placeholder="Leave blank if empty"
                        className="h-9 w-full rounded-md border border-slate-300 bg-white px-2.5 text-base sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-1 focus:ring-[#0D6E52]/30"
                      />
                    </div>
                  )}
                </div>

                <label className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={newFieldIsCalculated}
                    onChange={(e) => {
                      setNewFieldIsCalculated(e.target.checked);
                      if (fieldError) setFieldError(null);
                    }}
                    className="h-4 w-4 rounded border-slate-300 accent-[#0D6E52]"
                  />
                  <span>Calculated field (skip in data entry form)</span>
                </label>

                <p className="text-[11px] text-slate-500 leading-relaxed">
                  {newFieldIsCalculated ? (
                    <>
                      Skipped in the Add Row form. If you provide a formula, it fills existing rows
                      and automatically shifts down whenever new rows are added to{' '}
                      <span className="font-mono text-slate-700">{selectedEntry.table.name}</span>.
                    </>
                  ) : (
                    <>
                      Adds a column to the right edge of{' '}
                      <span className="font-mono text-slate-700">{selectedEntry.table.name}</span>. If
                      adjacent cells contain data, those columns shift right automatically so nothing is
                      overwritten.
                    </>
                  )}
                </p>

                <div className="rounded-lg border border-slate-200 bg-slate-50/70 p-2.5">
                  <div className="text-[11px] font-semibold text-slate-600 mb-1.5">
                    Existing fields ({selectedFields.length})
                  </div>
                  <div className="text-xs font-mono text-slate-700 leading-relaxed">
                    {selectedFields
                      .map((f) =>
                        isTableColumnCalculated(selectedEntry.table, f.col)
                          ? `${f.name} (fx)`
                          : f.name,
                      )
                      .join(' · ')}
                  </div>
                </div>

                {fieldError && (
                  <div className="rounded-md border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-700">
                    {fieldError}
                  </div>
                )}

                {fieldFeedback && (
                  <div className="flex items-center justify-between gap-2 rounded-md border border-[#A7F3D0] bg-[#ECFDF5] px-3 py-2 text-xs text-[#065F46]">
                    <span className="inline-flex items-center gap-1.5">
                      <Check className="h-3.5 w-3.5 shrink-0" />
                      {fieldFeedback}
                    </span>
                    <button
                      type="button"
                      onClick={() => setTab('add-row')}
                      className="font-semibold underline whitespace-nowrap cursor-pointer"
                    >
                      Add row now
                    </button>
                  </div>
                )}

                <div className="flex items-center justify-end gap-2 border-t border-slate-100 pt-3">
                  <button
                    type="button"
                    onClick={onClose}
                    className="h-9 sm:h-8 rounded-md border border-slate-200 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                  >
                    Close
                  </button>
                  <button
                    type="submit"
                    className="inline-flex h-9 sm:h-8 items-center gap-1.5 rounded-md bg-[#0D6E52] px-4 text-xs font-medium text-white hover:bg-[#065F46] transition-colors cursor-pointer"
                  >
                    <Plus className="h-3.5 w-3.5" />
                    Add Field
                  </button>
                </div>
              </form>
            ))}

          {/* ---------------- TAB: CREATE TABLE ---------------- */}
          {tab === 'create' && (
            <form onSubmit={handleCreateSubmit} className="space-y-4">
              {/* Sub-mode switch */}
              <div className="inline-flex rounded-lg border border-slate-200 bg-slate-100/80 p-0.5">
                <button
                  type="button"
                  onClick={() => {
                    setCreateSubMode('form');
                    setCreateError(null);
                  }}
                  className={`rounded-md px-3 py-1.5 text-xs font-medium transition-colors cursor-pointer ${
                    createSubMode === 'form'
                      ? 'bg-white text-[#065F46] shadow-sm'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Build new table
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setCreateSubMode('convert');
                    setCreateError(null);
                  }}
                  className={`rounded-md px-3 py-1.5 text-xs font-medium transition-colors cursor-pointer ${
                    createSubMode === 'convert'
                      ? 'bg-white text-[#065F46] shadow-sm'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Convert selection
                </button>
              </div>

              {createSubMode === 'form' ? (
                <>
                  <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                    <div className="sm:col-span-2">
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
                        placeholder="e.g. Expenses"
                        autoFocus
                        className="h-9 w-full rounded-md border border-slate-300 bg-white px-2.5 font-mono text-base sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-1 focus:ring-[#0D6E52]/30"
                      />
                      <p className="mt-1 text-[10px] text-slate-400">
                        No spaces. Letters, numbers, _ or . allowed.
                      </p>
                    </div>
                    <div>
                      <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                        Start cell ({activeSheet.name})
                      </label>
                      <input
                        type="text"
                        value={createStartCell}
                        onChange={(e) => {
                          setCreateStartCell(e.target.value);
                          if (createError) setCreateError(null);
                        }}
                        placeholder="A1"
                        className="h-9 w-full rounded-md border border-slate-300 bg-white px-2.5 font-mono text-base sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-1 focus:ring-[#0D6E52]/30"
                      />
                      <p className="mt-1 text-[10px] text-slate-400">Top-left header cell.</p>
                    </div>
                  </div>

                  {/* Field builder */}
                  <div className="space-y-2 rounded-lg border border-slate-200 bg-slate-50/60 p-3">
                    <div className="flex items-center justify-between">
                      <span className="text-[11px] font-semibold text-slate-700">
                        Fields / columns ({createFields.length})
                      </span>
                      <span className="text-[10px] text-slate-400">
                        Press Enter in the input below to add another
                      </span>
                    </div>

                    <div className="space-y-1.5 max-h-40 overflow-y-auto pr-0.5 grid-scroll">
                      {createFields.map((field, idx) => (
                        <div key={idx} className="flex items-center gap-2">
                          <span className="w-5 text-right text-[10px] font-mono text-slate-400 tabular-nums shrink-0">
                            {idx + 1}.
                          </span>
                          <input
                            type="text"
                            value={field}
                            onChange={(e) => {
                              const next = [...createFields];
                              next[idx] = e.target.value;
                              setCreateFields(next);
                              if (createError) setCreateError(null);
                            }}
                            placeholder={`Field ${idx + 1}`}
                            className="h-8 flex-1 rounded-md border border-slate-300 bg-white px-2.5 text-base sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-1 focus:ring-[#0D6E52]/30"
                          />
                          <button
                            type="button"
                            onClick={() =>
                              setCreateFields((prev) =>
                                prev.length > 1 ? prev.filter((_, i) => i !== idx) : prev,
                              )
                            }
                            disabled={createFields.length <= 1}
                            title="Remove field"
                            aria-label={`Remove field ${field || idx + 1}`}
                            className="flex h-8 w-8 shrink-0 items-center justify-center rounded-md text-slate-400 hover:bg-red-50 hover:text-red-600 disabled:opacity-30 cursor-pointer"
                          >
                            <Trash2 className="h-3.5 w-3.5" />
                          </button>
                        </div>
                      ))}
                    </div>

                    <div className="flex items-center gap-2 pt-1">
                      <span className="w-5 shrink-0" />
                      <input
                        type="text"
                        value={newCreateFieldText}
                        onChange={(e) => {
                          setNewCreateFieldText(e.target.value);
                          if (createError) setCreateError(null);
                        }}
                        onKeyDown={(e) => {
                          if (e.key === 'Enter') {
                            e.preventDefault();
                            handleAddCreateField();
                          }
                        }}
                        placeholder="Add field name…"
                        className="h-8 flex-1 rounded-md border border-dashed border-slate-300 bg-white px-2.5 text-base sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-1 focus:ring-[#0D6E52]/30"
                      />
                      <button
                        type="button"
                        onClick={handleAddCreateField}
                        className="inline-flex h-8 shrink-0 items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                      >
                        <Plus className="h-3.5 w-3.5" />
                        Add
                      </button>
                    </div>
                  </div>
                </>
              ) : (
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
              )}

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
              <div className="flex flex-wrap items-center gap-5 pt-0.5">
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
                {createSubMode === 'form' && (
                  <label className="inline-flex items-center gap-2 text-xs text-slate-700">
                    Starter rows
                    <input
                      type="number"
                      min={1}
                      max={50}
                      value={createInitialRows}
                      onChange={(e) => setCreateInitialRows(e.target.value)}
                      className="h-7 w-14 rounded-md border border-slate-300 bg-white px-2 text-center text-base sm:text-xs tabular-nums focus:border-[#0D6E52] focus:outline-none"
                    />
                  </label>
                )}
              </div>

              {createError && (
                <div className="rounded-md border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-700">
                  {createError}
                </div>
              )}

              <div className="flex flex-wrap items-center justify-between gap-3 border-t border-slate-100 pt-3">
                {createSubMode === 'form' ? (
                  <label className="inline-flex items-center gap-2 text-xs text-slate-600 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={createOpenAddRow}
                      onChange={(e) => setCreateOpenAddRow(e.target.checked)}
                      className="h-4 w-4 rounded border-slate-300 accent-[#0D6E52]"
                    />
                    Open row entry after creating
                  </label>
                ) : (
                  <span />
                )}
                <div className="flex items-center gap-2">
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
                    {createSubMode === 'form'
                      ? 'Create Table'
                      : isBlankSelection
                        ? 'Create Table'
                        : 'Convert to Table'}
                  </button>
                </div>
              </div>
            </form>
          )}

          {/* ---------------- TAB: METRICS ---------------- */}
          {tab === 'metrics' &&
            (allTables.length === 0 || !selectedEntry ? (
              renderEmptyTablesState()
            ) : (
              <div className="space-y-4">
                {renderTableSelector()}
                <TableMetricsPanel
                  table={selectedEntry.table}
                  sheet={selectedEntry.sheet}
                  workbook={workbook}
                  evaluated={selectedEvaluated}
                  onUpdateMetrics={(sheetId, tableId, nextMetrics) =>
                    onUpdateTable(sheetId, tableId, { metrics: nextMetrics })
                  }
                />
              </div>
            ))}

          {/* ---------------- TAB: MANAGE ---------------- */}
          {tab === 'manage' &&
            (allTables.length === 0 ? (
              renderEmptyTablesState()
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
                        <span className="font-mono text-xs font-semibold truncate">
                          {table.name}
                        </span>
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
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <span className="text-[11px] font-medium text-slate-500">
                        On sheet{' '}
                        <strong className="text-slate-700">{selectedEntry.sheet.name}</strong>
                        {selectedDataBounds && (
                          <>
                            {' '}
                            ·{' '}
                            {selectedDataBounds.hasDataRows
                              ? selectedDataBounds.maxRow - selectedDataBounds.minRow + 1
                              : 0}{' '}
                            data rows
                          </>
                        )}
                      </span>
                      <div className="flex items-center gap-3 text-[11px] font-medium">
                        <button
                          type="button"
                          onClick={() => setTab('add-row')}
                          className="text-[#0D6E52] hover:underline cursor-pointer"
                        >
                          Add row
                        </button>
                        <button
                          type="button"
                          onClick={() => setTab('add-field')}
                          className="text-[#0D6E52] hover:underline cursor-pointer"
                        >
                          Add field
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            onJumpToTable(selectedEntry.sheet.id, selectedEntry.table.range);
                            onClose();
                          }}
                          className="text-slate-600 hover:text-slate-900 hover:underline cursor-pointer"
                        >
                          Go to table
                        </button>
                      </div>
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

                    {/* Field reference & calculated field settings list */}
                    <div className="rounded-lg border border-slate-200 bg-slate-50/70 p-2.5">
                      <div className="flex items-center justify-between mb-1.5 gap-2">
                        <span className="text-[11px] font-semibold text-slate-600">
                          Fields &amp; calculated formulas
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
                      <div className="max-h-52 overflow-y-auto space-y-1.5 grid-scroll">
                        {selectedFields.map((field) => {
                          const colOffset = field.col - selectedEntry.table.range.minCol;
                          const isCalc = Object.prototype.hasOwnProperty.call(
                            editCalculatedFields,
                            colOffset,
                          );
                          const calcCfg = editCalculatedFields[colOffset];
                          const refText = formatStructuredRef(
                            editName.trim() || selectedEntry.table.name,
                            field.name,
                          );
                          const isCopied = copiedRef === refText;
                          const defaultBaseRow = selectedDataBounds?.hasDataRows
                            ? selectedDataBounds.minRow
                            : selectedEntry.table.range.minRow + 1;
                          return (
                            <div
                              key={field.col}
                              className="rounded bg-white px-2 py-1.5 border border-slate-200/80 space-y-1.5"
                            >
                              <div className="flex items-center justify-between gap-2">
                                <button
                                  type="button"
                                  onClick={() => handleCopy(refText)}
                                  className="flex flex-1 min-w-0 items-center gap-1.5 text-left hover:text-[#0D6E52] transition-colors cursor-pointer"
                                  title={`Copy ${refText}`}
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
                                <button
                                  type="button"
                                  onClick={() => handleCopy(formatThisRowRef(field.name))}
                                  className="shrink-0 rounded border border-slate-200 bg-slate-50 px-1.5 py-0.5 font-mono text-[10px] text-slate-600 hover:border-[#0D6E52] hover:bg-[#ECFDF5] hover:text-[#065F46] transition-colors cursor-pointer"
                                  title={`Copy row reference ${formatThisRowRef(field.name)}`}
                                >
                                  {copiedRef === formatThisRowRef(field.name) ? 'Copied' : '[@]'}
                                </button>
                                <button
                                  type="button"
                                  onClick={() => {
                                    setEditError(null);
                                    setEditCalculatedFields((prev) => {
                                      const next = { ...prev };
                                      if (Object.prototype.hasOwnProperty.call(next, colOffset)) {
                                        delete next[colOffset];
                                      } else {
                                        const detectedTemplate = findCalculatedFieldTemplate(
                                          selectedEntry.table,
                                          field.col,
                                          selectedEntry.sheet.cells,
                                        );
                                        next[colOffset] = detectedTemplate ?? {
                                          baseRow: defaultBaseRow,
                                        };
                                      }
                                      return next;
                                    });
                                  }}
                                  className={`shrink-0 rounded border px-2 py-0.5 text-[10px] font-medium transition-colors cursor-pointer ${
                                    isCalc
                                      ? 'border-[#0D6E52] bg-[#ECFDF5] text-[#065F46]'
                                      : 'border-slate-200 bg-slate-50 text-slate-600 hover:bg-slate-100'
                                  }`}
                                >
                                  <span className="font-mono mr-1">fx</span>
                                  {isCalc ? 'Calculated' : 'Mark calculated'}
                                </button>
                              </div>
                              {isCalc && (
                                <div className="flex items-center gap-1.5">
                                  <input
                                    type="text"
                                    value={calcCfg?.formula ?? ''}
                                    onChange={(e) => {
                                      const val = e.target.value;
                                      setEditError(null);
                                      setEditCalculatedFields((prev) => ({
                                        ...prev,
                                        [colOffset]: {
                                          formula: val,
                                          baseRow: prev[colOffset]?.baseRow ?? defaultBaseRow,
                                        },
                                      }));
                                    }}
                                    placeholder={`Formula for row ${(calcCfg?.baseRow ?? defaultBaseRow) + 1} (e.g. =[@[Qty]]*[@[Price]])`}
                                    className="h-7 flex-1 min-w-0 rounded border border-slate-300 bg-slate-50/50 px-2 font-mono text-[11px] text-slate-800 focus:border-[#0D6E52] focus:bg-white focus:outline-none focus:ring-1 focus:ring-[#0D6E52]/30"
                                  />
                                  {onApplyCalculatedFormula && (
                                    <button
                                      type="button"
                                      disabled={!calcCfg?.formula?.trim().startsWith('=')}
                                      onClick={() => {
                                        const f = calcCfg?.formula?.trim() ?? '';
                                        if (!f.startsWith('=')) return;
                                        onApplyCalculatedFormula(
                                          selectedEntry.sheet.id,
                                          selectedEntry.table.id,
                                          field.col,
                                          f,
                                          calcCfg?.baseRow ?? defaultBaseRow,
                                        );
                                      }}
                                      className="h-7 shrink-0 rounded border border-[#0D6E52]/30 bg-[#ECFDF5] px-2 text-[10px] font-medium text-[#065F46] hover:bg-[#D1FAE5] disabled:opacity-40 cursor-pointer whitespace-nowrap"
                                    >
                                      Apply down
                                    </button>
                                  )}
                                </div>
                              )}
                            </div>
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
                      <div className="flex flex-wrap items-center gap-2">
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
                        {onSendToSqlite && (
                          <button
                            type="button"
                            onClick={() => {
                              const id = selectedEntry.table.id;
                              onClose();
                              onSendToSqlite(id);
                            }}
                            className="inline-flex h-8 items-center gap-1.5 rounded-md border border-slate-200 bg-white px-2.5 text-xs font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] cursor-pointer"
                          >
                            <Database className="h-3.5 w-3.5" />
                            Send to SQLite…
                          </button>
                        )}
                      </div>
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
            ))}
        </div>
      </div>
    </div>
  );
};
