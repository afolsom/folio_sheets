import {
  ArrowDown,
  ArrowUp,
  BarChart2,
  Bold,
  Copy,
  Crosshair,
  GitCompareArrows,
  Hash,
  Italic,
  Layers,
  Lock,
  Palette,
  Pencil,
  Plus,
  Sparkles,
  Trash2,
  Unlock,
  X,
} from 'lucide-react';
import React, { useEffect, useRef, useState } from 'react';
import {
  CF_OPERATOR_OPTIONS,
  CF_STYLE_PRESETS,
  COLOR_SCALE_PRESETS,
  DATA_BAR_COLOR_PRESETS,
  createConditionalFormatId,
  formatCellRefWithLocks,
  getCompareCellPreviewHint,
  parseCompareRefInput,
  summarizeConditionalRule,
} from '../spreadsheet/conditionalFormatUtils';
import {
  type ConditionalFormatDraftSnapshot,
  formatSheetRefPrefix,
} from '../spreadsheet/rangePicker';
import { formatRangeA1, parseA1RangeInput } from '../spreadsheet/tableUtils';
import type {
  ConditionalCellOperator,
  ConditionalFormatRule,
  ConditionalFormatStyle,
  ConditionalRuleKind,
  NormalizedRange,
  SheetData,
  WorkbookData,
} from '../spreadsheet/types';

interface ConditionalFormatModalProps {
  open: boolean;
  sheet: SheetData;
  workbook?: WorkbookData;
  selectionRange: NormalizedRange;
  restoreDraft: ConditionalFormatDraftSnapshot | null;
  onClearRestoreDraft: () => void;
  onUpdateRules: (rules: ConditionalFormatRule[]) => void;
  onClose: () => void;
  onStartPickRange: (snapshot: ConditionalFormatDraftSnapshot) => void;
  onStartPickRefCell: (snapshot: ConditionalFormatDraftSnapshot) => void;
}

const RULE_TYPE_CARDS: {
  kind: ConditionalRuleKind;
  label: string;
  desc: string;
  icon: React.FC<{ className?: string }>;
}[] = [
  { kind: 'cell-value', label: 'Cell value', desc: 'Compare to a number or text', icon: Hash },
  {
    kind: 'compare-cell',
    label: 'Compare to cell',
    desc: 'Carries down with each row',
    icon: GitCompareArrows,
  },
  {
    kind: 'color-scale',
    label: 'Color scale',
    desc: 'Gradient heat map across range',
    icon: Palette,
  },
  {
    kind: 'data-bar',
    label: 'Data bars',
    desc: 'In-cell horizontal bar chart',
    icon: BarChart2,
  },
  {
    kind: 'duplicate-rows',
    label: 'Duplicate rows',
    desc: 'Highlight full matching rows',
    icon: Layers,
  },
  {
    kind: 'duplicate-values',
    label: 'Duplicate values',
    desc: 'Highlight repeated cells',
    icon: Copy,
  },
  {
    kind: 'unique-values',
    label: 'Unique values',
    desc: 'Highlight cells appearing once',
    icon: Sparkles,
  },
];

function makeDefaultRule(range: NormalizedRange): ConditionalFormatRule {
  return {
    id: createConditionalFormatId(),
    enabled: true,
    range,
    kind: 'cell-value',
    operator: 'gt',
    value: '0',
    refCell: { row: range.minRow, col: range.minCol + 1 },
    refLockRow: false,
    refLockCol: false,
    style: { bg: '#D1FAE5', color: '#065F46' },
    colorScale: {
      preset: COLOR_SCALE_PRESETS[0].id,
      minColor: COLOR_SCALE_PRESETS[0].minColor,
      midColor: COLOR_SCALE_PRESETS[0].midColor,
      maxColor: COLOR_SCALE_PRESETS[0].maxColor,
    },
    dataBar: {
      color: DATA_BAR_COLOR_PRESETS[0].color,
      negativeColor: DATA_BAR_COLOR_PRESETS[0].negativeColor,
      gradient: true,
    },
  };
}

function RuleSwatch({ rule }: { rule: ConditionalFormatRule }) {
  if (rule.kind === 'color-scale' && rule.colorScale) {
    const bg = rule.colorScale.midColor
      ? `linear-gradient(to right, ${rule.colorScale.minColor}, ${rule.colorScale.midColor}, ${rule.colorScale.maxColor})`
      : `linear-gradient(to right, ${rule.colorScale.minColor}, ${rule.colorScale.maxColor})`;
    return (
      <span
        className="inline-flex h-7 w-11 shrink-0 rounded border border-slate-300/80"
        style={{ background: bg }}
      />
    );
  }
  if (rule.kind === 'data-bar' && rule.dataBar) {
    return (
      <span className="relative inline-flex h-7 w-11 shrink-0 items-center overflow-hidden rounded border border-slate-200 bg-white p-0.5">
        <span
          className="h-full rounded-[2px]"
          style={{
            width: '72%',
            background: rule.dataBar.gradient !== false
              ? `linear-gradient(to right, ${rule.dataBar.color}CC, ${rule.dataBar.color}44)`
              : `${rule.dataBar.color}88`,
            border: `1px solid ${rule.dataBar.color}99`,
          }}
        />
      </span>
    );
  }
  const st = rule.style ?? {};
  return (
    <span
      className="inline-flex h-7 w-11 shrink-0 items-center justify-center rounded border border-slate-200 text-xs"
      style={{
        backgroundColor: st.bg ?? '#FFFFFF',
        color: st.color ?? '#0F172A',
        fontWeight: st.bold ? 700 : 500,
        fontStyle: st.italic ? 'italic' : 'normal',
      }}
    >
      Aa
    </span>
  );
}

export const ConditionalFormatModal: React.FC<ConditionalFormatModalProps> = ({
  open,
  sheet,
  workbook,
  selectionRange,
  restoreDraft,
  onClearRestoreDraft,
  onUpdateRules,
  onClose,
  onStartPickRange,
  onStartPickRefCell,
}) => {
  const rules = sheet.conditionalFormats ?? [];
  const [editorMode, setEditorMode] = useState<'list' | 'create' | 'edit'>('list');
  const [editingId, setEditingId] = useState<string | null>(null);
  const [draft, setDraft] = useState<ConditionalFormatRule>(() => makeDefaultRule(selectionRange));
  const [rangeText, setRangeText] = useState(() => formatRangeA1(selectionRange));
  const [refText, setRefText] = useState('');
  const [error, setError] = useState<string | null>(null);
  const [confirmClearAll, setConfirmClearAll] = useState(false);
  const prevOpenRef = useRef(false);

  // Restore snapshot after interactive range/cell pick; only reset to list on closed->open transition
  useEffect(() => {
    const wasOpen = prevOpenRef.current;
    prevOpenRef.current = open;
    if (!open) return;
    if (restoreDraft) {
      setEditorMode(restoreDraft.mode);
      setEditingId(restoreDraft.editingId);
      setDraft(restoreDraft.rule);
      setRangeText(restoreDraft.rangeText);
      setRefText(restoreDraft.refText);
      setError(null);
      onClearRestoreDraft();
    } else if (!wasOpen) {
      setEditorMode('list');
      setEditingId(null);
      setError(null);
      setConfirmClearAll(false);
    }
  }, [open, restoreDraft, onClearRestoreDraft]);

  useEffect(() => {
    if (!open) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        if (editorMode !== 'list') {
          setEditorMode('list');
          setError(null);
        } else {
          onClose();
        }
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [open, editorMode, onClose]);

  if (!open) return null;

  const openCreate = () => {
    const next = makeDefaultRule(selectionRange);
    // Pick a smart default comparison cell to the right (clamped within sheet)
    const defaultRefCol = Math.min(sheet.colCount - 1, selectionRange.maxCol + 1);
    const refAddr = { row: selectionRange.minRow, col: defaultRefCol };
    next.refCell = refAddr;
    setDraft(next);
    setRangeText(formatRangeA1(selectionRange));
    setRefText(formatCellRefWithLocks(refAddr, false, false));
    setEditingId(null);
    setError(null);
    setEditorMode('create');
  };

  const openEdit = (rule: ConditionalFormatRule) => {
    setDraft({
      ...rule,
      style: rule.style ? { ...rule.style } : { bg: '#D1FAE5', color: '#065F46' },
      colorScale: rule.colorScale
        ? { ...rule.colorScale }
        : {
            preset: COLOR_SCALE_PRESETS[0].id,
            minColor: COLOR_SCALE_PRESETS[0].minColor,
            midColor: COLOR_SCALE_PRESETS[0].midColor,
            maxColor: COLOR_SCALE_PRESETS[0].maxColor,
          },
      dataBar: rule.dataBar
        ? { ...rule.dataBar }
        : {
            color: DATA_BAR_COLOR_PRESETS[0].color,
            negativeColor: DATA_BAR_COLOR_PRESETS[0].negativeColor,
            gradient: true,
          },
    });
    setRangeText(formatRangeA1(rule.range));
    if (rule.refNamedRange) {
      setRefText(rule.refNamedRange);
    } else if (rule.refCell) {
      const crossPrefix =
        rule.refSheetId && rule.refSheetId !== sheet.id
          ? (() => {
              const refSheet = workbook?.sheets.find((s) => s.id === rule.refSheetId);
              return refSheet ? formatSheetRefPrefix(refSheet.name) : '';
            })()
          : '';
      setRefText(
        `${crossPrefix}${formatCellRefWithLocks(rule.refCell, rule.refLockRow, rule.refLockCol)}`,
      );
    } else {
      setRefText(
        formatCellRefWithLocks(
          { row: rule.range.minRow, col: Math.min(sheet.colCount - 1, rule.range.maxCol + 1) },
          false,
          false,
        ),
      );
    }
    setEditingId(rule.id);
    setError(null);
    setEditorMode('edit');
  };

  const updateDraftStyle = (patch: Partial<ConditionalFormatStyle>) => {
    setDraft((prev) => ({
      ...prev,
      style: { ...(prev.style ?? {}), ...patch },
    }));
  };

  const buildSnapshot = (overrideRange?: NormalizedRange): ConditionalFormatDraftSnapshot => {
    const syncedRange = overrideRange ?? parseA1RangeInput(rangeText) ?? draft.range;
    return {
      mode: editorMode === 'edit' ? 'edit' : 'create',
      editingId,
      rule: { ...draft, range: syncedRange },
      rangeText,
      refText,
    };
  };

  const handleSave = () => {
    const parsedRange = parseA1RangeInput(rangeText);
    if (!parsedRange) {
      setError('Enter a valid range such as B2:B20 or A2:E50.');
      return;
    }
    const clampedRange: NormalizedRange = {
      minRow: Math.max(0, Math.min(sheet.rowCount - 1, parsedRange.minRow)),
      maxRow: Math.max(0, Math.min(sheet.rowCount - 1, parsedRange.maxRow)),
      minCol: Math.max(0, Math.min(sheet.colCount - 1, parsedRange.minCol)),
      maxCol: Math.max(0, Math.min(sheet.colCount - 1, parsedRange.maxCol)),
    };

    const nextRule: ConditionalFormatRule = {
      id: editingId ?? draft.id ?? createConditionalFormatId(),
      enabled: draft.enabled,
      range: clampedRange,
      kind: draft.kind,
    };

    if (draft.kind === 'cell-value') {
      const op = draft.operator ?? 'gt';
      const opDef = CF_OPERATOR_OPTIONS.find((o) => o.value === op);
      if (opDef?.needsValue && (draft.value ?? '').trim() === '') {
        setError('Enter a value to compare against.');
        return;
      }
      if (opDef?.needsValue2 && (draft.value2 ?? '').trim() === '') {
        setError('Enter both minimum and maximum values.');
        return;
      }
      nextRule.operator = op;
      if (opDef?.needsValue) nextRule.value = (draft.value ?? '').trim();
      if (opDef?.needsValue2) nextRule.value2 = (draft.value2 ?? '').trim();
      nextRule.style = draft.style;
    } else if (draft.kind === 'compare-cell') {
      const parsedRef = parseCompareRefInput(refText, sheet, workbook);
      if (!parsedRef) {
        setError('Enter or pick a valid reference cell (e.g. C2, $C$2) or named cell.');
        return;
      }
      nextRule.operator = draft.operator ?? 'gt';
      if (parsedRef.kind === 'named') {
        nextRule.refNamedRange = parsedRef.name;
      } else {
        nextRule.refCell = parsedRef.addr;
        nextRule.refLockRow = draft.refLockRow ?? parsedRef.lockRow;
        nextRule.refLockCol = draft.refLockCol ?? parsedRef.lockCol;
        if (parsedRef.sheetId) nextRule.refSheetId = parsedRef.sheetId;
      }
      nextRule.style = draft.style;
    } else if (
      draft.kind === 'duplicate-rows' ||
      draft.kind === 'duplicate-values' ||
      draft.kind === 'unique-values'
    ) {
      nextRule.style = draft.style;
    } else if (draft.kind === 'color-scale') {
      nextRule.colorScale = draft.colorScale;
    } else if (draft.kind === 'data-bar') {
      nextRule.dataBar = draft.dataBar;
    }

    const nextRules =
      editorMode === 'edit' && editingId
        ? rules.map((r) => (r.id === editingId ? nextRule : r))
        : [...rules, nextRule];
    onUpdateRules(nextRules);
    setEditorMode('list');
    setEditingId(null);
    setError(null);
  };

  const handleToggleEnabled = (id: string) => {
    onUpdateRules(rules.map((r) => (r.id === id ? { ...r, enabled: !r.enabled } : r)));
  };

  const handleDelete = (id: string) => {
    onUpdateRules(rules.filter((r) => r.id !== id));
  };

  const handleDuplicate = (rule: ConditionalFormatRule) => {
    const idx = rules.findIndex((r) => r.id === rule.id);
    const copy: ConditionalFormatRule = {
      ...rule,
      id: createConditionalFormatId(),
      range: { ...rule.range },
      ...(rule.refCell ? { refCell: { ...rule.refCell } } : {}),
      ...(rule.style ? { style: { ...rule.style } } : {}),
      ...(rule.colorScale ? { colorScale: { ...rule.colorScale } } : {}),
      ...(rule.dataBar ? { dataBar: { ...rule.dataBar } } : {}),
    };
    const next = [...rules];
    next.splice(idx + 1, 0, copy);
    onUpdateRules(next);
  };

  const handleMove = (idx: number, dir: -1 | 1) => {
    const target = idx + dir;
    if (target < 0 || target >= rules.length) return;
    const next = [...rules];
    const [item] = next.splice(idx, 1);
    next.splice(target, 0, item);
    onUpdateRules(next);
  };

  const activeOpOptions =
    draft.kind === 'compare-cell'
      ? CF_OPERATOR_OPTIONS.filter((o) => o.allowCompareCell)
      : CF_OPERATOR_OPTIONS;
  const currentOpDef = CF_OPERATOR_OPTIONS.find((o) => o.value === (draft.operator ?? 'gt'));
  const needsHighlightStyle =
    draft.kind !== 'color-scale' && draft.kind !== 'data-bar';

  const liveCompareParsed =
    draft.kind === 'compare-cell' ? parseCompareRefInput(refText, sheet, workbook) : null;
  const liveRefParsed = liveCompareParsed?.kind === 'cell' ? liveCompareParsed : null;
  const activeNamedRef = liveCompareParsed?.kind === 'named' ? liveCompareParsed : null;
  const namedRanges = workbook?.namedRanges ?? [];
  const liveComparePreview =
    draft.kind === 'compare-cell' && liveCompareParsed
      ? liveCompareParsed.kind === 'named'
        ? getCompareCellPreviewHint(
            {
              ...draft,
              range: parseA1RangeInput(rangeText) ?? draft.range,
              refNamedRange: liveCompareParsed.name,
              refCell: undefined,
              refSheetId: undefined,
            },
            workbook,
            sheet.id,
          )
        : getCompareCellPreviewHint(
            {
              ...draft,
              range: parseA1RangeInput(rangeText) ?? draft.range,
              refNamedRange: undefined,
              refCell: liveCompareParsed.addr,
              refSheetId: liveCompareParsed.sheetId,
              refLockRow: draft.refLockRow ?? liveCompareParsed.lockRow,
              refLockCol: draft.refLockCol ?? liveCompareParsed.lockCol,
            },
            workbook,
            sheet.id,
          )
      : null;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/35 p-3 sm:p-4"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div
        role="dialog"
        aria-modal="true"
        aria-label="Conditional formatting"
        className="flex max-h-[88vh] w-full max-w-xl flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-2xl"
      >
        {/* Header */}
        <div className="flex items-center justify-between gap-3 border-b border-slate-200 px-4 py-3">
          <div className="flex items-center gap-2 min-w-0">
            <span className="inline-flex h-7 w-7 shrink-0 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#0D6E52]">
              <Palette className="h-4 w-4" />
            </span>
            <div className="min-w-0">
              <h2 className="text-sm font-semibold text-slate-900 truncate">
                {editorMode === 'list'
                  ? `Conditional Formatting — ${sheet.name}`
                  : editorMode === 'edit'
                    ? 'Edit Conditional Format Rule'
                    : 'New Conditional Format Rule'}
              </h2>
              <p className="text-[11px] text-slate-500">
                {editorMode === 'list'
                  ? 'Top rules take priority when formatting overlaps.'
                  : 'Changes apply live to matching cells on this worksheet.'}
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded-md p-1.5 text-slate-400 hover:bg-slate-100 hover:text-slate-700 cursor-pointer"
            aria-label="Close conditional formatting"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Body */}
        <div className="flex-1 overflow-y-auto p-4">
          {editorMode === 'list' ? (
            <div className="space-y-3">
              <div className="flex items-center justify-between gap-2">
                <button
                  type="button"
                  onClick={openCreate}
                  className="inline-flex h-8 items-center gap-1.5 rounded-md bg-[#0D6E52] px-3 text-xs font-semibold text-white hover:bg-[#065F46] cursor-pointer whitespace-nowrap"
                >
                  <Plus className="h-3.5 w-3.5" />
                  Add rule
                </button>
                {rules.length > 0 && (
                  confirmClearAll ? (
                    <div className="flex items-center gap-1.5">
                      <span className="text-[11px] text-slate-600">Clear all {rules.length} rules?</span>
                      <button
                        type="button"
                        onClick={() => {
                          onUpdateRules([]);
                          setConfirmClearAll(false);
                        }}
                        className="rounded bg-red-600 px-2 py-1 text-[11px] font-semibold text-white hover:bg-red-700 cursor-pointer"
                      >
                        Clear
                      </button>
                      <button
                        type="button"
                        onClick={() => setConfirmClearAll(false)}
                        className="rounded px-2 py-1 text-[11px] text-slate-600 hover:bg-slate-100 cursor-pointer"
                      >
                        Cancel
                      </button>
                    </div>
                  ) : (
                    <button
                      type="button"
                      onClick={() => setConfirmClearAll(true)}
                      className="text-[11px] font-medium text-slate-500 hover:text-red-600 cursor-pointer"
                    >
                      Clear all on sheet
                    </button>
                  )
                )}
              </div>

              {rules.length === 0 ? (
                <div className="rounded-lg border border-dashed border-slate-200 bg-slate-50/70 px-4 py-10 text-center">
                  <Palette className="mx-auto mb-2 h-6 w-6 text-slate-400" />
                  <p className="text-xs font-medium text-slate-700">
                    No conditional formatting rules on {sheet.name}
                  </p>
                  <p className="mt-1 text-[11px] text-slate-500">
                    Add color scales, data bars, duplicate row highlights, value rules, or cell-to-cell comparisons that carry down automatically.
                  </p>
                </div>
              ) : (
                <div className="space-y-2">
                  {rules.map((rule, idx) => (
                    <div
                      key={rule.id}
                      className={`flex items-center gap-2.5 rounded-lg border px-2.5 py-2 transition-colors ${
                        rule.enabled
                          ? 'border-slate-200 bg-white'
                          : 'border-slate-200/70 bg-slate-50/70 opacity-65'
                      }`}
                    >
                      <input
                        type="checkbox"
                        checked={rule.enabled}
                        onChange={() => handleToggleEnabled(rule.id)}
                        aria-label={`Enable rule ${summarizeConditionalRule(rule)}`}
                        className="h-3.5 w-3.5 shrink-0 accent-[#0D6E52] cursor-pointer"
                      />
                      <RuleSwatch rule={rule} />
                      <div className="min-w-0 flex-1">
                        <p className="truncate text-xs font-medium text-slate-800">
                          {summarizeConditionalRule(rule)}
                        </p>
                        {rule.kind === 'compare-cell' && (
                          <p className="truncate text-[10px] text-slate-500">
                            {getCompareCellPreviewHint(rule, workbook, sheet.id)}
                          </p>
                        )}
                      </div>
                      <div className="flex items-center gap-0.5 shrink-0">
                        <button
                          type="button"
                          onClick={() => handleMove(idx, -1)}
                          disabled={idx === 0}
                          className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700 disabled:opacity-30 cursor-pointer"
                          title="Move up (higher priority)"
                          aria-label="Move rule up"
                        >
                          <ArrowUp className="h-3.5 w-3.5" />
                        </button>
                        <button
                          type="button"
                          onClick={() => handleMove(idx, 1)}
                          disabled={idx === rules.length - 1}
                          className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700 disabled:opacity-30 cursor-pointer"
                          title="Move down (lower priority)"
                          aria-label="Move rule down"
                        >
                          <ArrowDown className="h-3.5 w-3.5" />
                        </button>
                        <button
                          type="button"
                          onClick={() => handleDuplicate(rule)}
                          className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700 cursor-pointer"
                          title="Duplicate rule"
                          aria-label="Duplicate rule"
                        >
                          <Copy className="h-3.5 w-3.5" />
                        </button>
                        <button
                          type="button"
                          onClick={() => openEdit(rule)}
                          className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-[#0D6E52] cursor-pointer"
                          title="Edit rule"
                          aria-label="Edit rule"
                        >
                          <Pencil className="h-3.5 w-3.5" />
                        </button>
                        <button
                          type="button"
                          onClick={() => handleDelete(rule.id)}
                          className="rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-600 cursor-pointer"
                          title="Delete rule"
                          aria-label="Delete rule"
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                        </button>
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </div>
          ) : (
            <div className="space-y-4">
              {/* Apply to range */}
              <div>
                <label className="mb-1 block text-[11px] font-semibold text-slate-700">
                  Apply to range
                </label>
                <div className="flex items-center gap-1.5">
                  <input
                    type="text"
                    value={rangeText}
                    onChange={(e) => {
                      setRangeText(e.target.value);
                      if (error) setError(null);
                    }}
                    placeholder="e.g. B2:B20"
                    className="h-8 flex-1 rounded-md border border-slate-300 bg-white px-2.5 font-mono text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-1 focus:ring-[#0D6E52]/30"
                  />
                  <button
                    type="button"
                    onClick={() => onStartPickRange(buildSnapshot())}
                    className="inline-flex h-8 shrink-0 items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 text-xs font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] cursor-pointer whitespace-nowrap"
                    title="Pick range on worksheet"
                  >
                    <Crosshair className="h-3.5 w-3.5" />
                    Select range
                  </button>
                </div>
              </div>

              {/* Rule Type */}
              <div>
                <label className="mb-1.5 block text-[11px] font-semibold text-slate-700">
                  Rule type
                </label>
                <div className="grid grid-cols-2 sm:grid-cols-3 gap-1.5">
                  {RULE_TYPE_CARDS.map(({ kind, label, desc, icon: Icon }) => {
                    const active = draft.kind === kind;
                    return (
                      <button
                        key={kind}
                        type="button"
                        onClick={() => {
                          setError(null);
                          setDraft((prev) => {
                            const nextOp: ConditionalCellOperator =
                              kind === 'compare-cell' &&
                              !CF_OPERATOR_OPTIONS.find((o) => o.value === prev.operator)?.allowCompareCell
                                ? 'gt'
                                : (prev.operator ?? 'gt');
                            return { ...prev, kind, operator: nextOp };
                          });
                        }}
                        className={`flex flex-col items-start gap-0.5 rounded-lg border px-2.5 py-2 text-left transition-colors cursor-pointer ${
                          active
                            ? 'border-[#0D6E52] bg-[#ECFDF5] text-[#065F46]'
                            : 'border-slate-200 bg-white text-slate-700 hover:border-slate-300 hover:bg-slate-50'
                        }`}
                      >
                        <span className="inline-flex items-center gap-1.5 text-[11px] font-semibold">
                          <Icon className="h-3.5 w-3.5 shrink-0" />
                          {label}
                        </span>
                        <span className="text-[10px] leading-tight opacity-75">{desc}</span>
                      </button>
                    );
                  })}
                </div>
              </div>

              {/* Type-specific settings */}
              {draft.kind === 'cell-value' && (
                <div className="rounded-lg border border-slate-200 bg-slate-50/70 p-3 space-y-2.5">
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                    <div>
                      <label className="mb-1 block text-[11px] font-medium text-slate-600">
                        Condition
                      </label>
                      <select
                        value={draft.operator ?? 'gt'}
                        onChange={(e) =>
                          setDraft((prev) => ({
                            ...prev,
                            operator: e.target.value as ConditionalCellOperator,
                          }))
                        }
                        className="h-8 w-full rounded-md border border-slate-300 bg-white px-2 text-xs text-slate-800 focus:border-[#0D6E52] focus:outline-none"
                      >
                        {activeOpOptions.map((o) => (
                          <option key={o.value} value={o.value}>
                            {o.label}
                          </option>
                        ))}
                      </select>
                    </div>
                    {currentOpDef?.needsValue && (
                      <div>
                        <label className="mb-1 block text-[11px] font-medium text-slate-600">
                          {currentOpDef.needsValue2 ? 'Minimum value' : 'Value'}
                        </label>
                        <input
                          type="text"
                          value={draft.value ?? ''}
                          onChange={(e) => {
                            setDraft((prev) => ({ ...prev, value: e.target.value }));
                            if (error) setError(null);
                          }}
                          placeholder="e.g. 100 or Paid"
                          className="h-8 w-full rounded-md border border-slate-300 bg-white px-2.5 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
                        />
                      </div>
                    )}
                  </div>
                  {currentOpDef?.needsValue2 && (
                    <div>
                      <label className="mb-1 block text-[11px] font-medium text-slate-600">
                        Maximum value
                      </label>
                      <input
                        type="text"
                        value={draft.value2 ?? ''}
                        onChange={(e) => {
                          setDraft((prev) => ({ ...prev, value2: e.target.value }));
                          if (error) setError(null);
                        }}
                        placeholder="e.g. 500"
                        className="h-8 w-full rounded-md border border-slate-300 bg-white px-2.5 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
                      />
                    </div>
                  )}
                </div>
              )}

              {draft.kind === 'compare-cell' && (
                <div className="rounded-lg border border-slate-200 bg-slate-50/70 p-3 space-y-2.5">
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                    <div>
                      <label className="mb-1 block text-[11px] font-medium text-slate-600">
                        Condition
                      </label>
                      <select
                        value={draft.operator ?? 'gt'}
                        onChange={(e) =>
                          setDraft((prev) => ({
                            ...prev,
                            operator: e.target.value as ConditionalCellOperator,
                          }))
                        }
                        className="h-8 w-full rounded-md border border-slate-300 bg-white px-2 text-xs text-slate-800 focus:border-[#0D6E52] focus:outline-none"
                      >
                        {activeOpOptions.map((o) => (
                          <option key={o.value} value={o.value}>
                            {o.label}
                          </option>
                        ))}
                      </select>
                    </div>
                    <div>
                      <label className="mb-1 block text-[11px] font-medium text-slate-600">
                        Compare to cell or name
                      </label>
                      <div className="flex items-center gap-1.5">
                        <input
                          type="text"
                          value={refText}
                          onChange={(e) => {
                            const val = e.target.value;
                            setRefText(val);
                            const parsed = parseCompareRefInput(val, sheet, workbook);
                            if (parsed?.kind === 'named') {
                              setDraft((prev) => ({
                                ...prev,
                                refNamedRange: parsed.name,
                                refCell: undefined,
                                refSheetId: undefined,
                              }));
                            } else if (parsed?.kind === 'cell') {
                              setDraft((prev) => ({
                                ...prev,
                                refNamedRange: undefined,
                                refCell: parsed.addr,
                                refSheetId: parsed.sheetId,
                                refLockRow: parsed.lockRow,
                                refLockCol: parsed.lockCol,
                              }));
                            }
                            if (error) setError(null);
                          }}
                          placeholder="e.g. C2, $C$2, or Target"
                          className="h-8 flex-1 min-w-0 rounded-md border border-slate-300 bg-white px-2.5 font-mono text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
                        />
                        <button
                          type="button"
                          onClick={() => onStartPickRefCell(buildSnapshot())}
                          className="inline-flex h-8 shrink-0 items-center gap-1 rounded-md border border-slate-300 bg-white px-2 text-xs font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] cursor-pointer whitespace-nowrap"
                          title="Click a cell on the worksheet"
                        >
                          <Crosshair className="h-3.5 w-3.5" />
                          Pick
                        </button>
                      </div>
                    </div>
                  </div>
                  {namedRanges.length > 0 && (
                    <div className="flex flex-wrap items-center gap-1.5">
                      <span className="text-[10px] font-medium text-slate-500">Named cells:</span>
                      {namedRanges.map((nr) => {
                        const isActive =
                          activeNamedRef?.name.toLowerCase() === nr.name.toLowerCase();
                        return (
                          <button
                            key={nr.id}
                            type="button"
                            onClick={() => {
                              setRefText(nr.name);
                              setDraft((prev) => ({
                                ...prev,
                                refNamedRange: nr.name,
                                refCell: undefined,
                                refSheetId: undefined,
                              }));
                              if (error) setError(null);
                            }}
                            className={`rounded border px-2 py-0.5 font-mono text-[10px] transition-colors cursor-pointer ${
                              isActive
                                ? 'border-[#0D6E52] bg-[#D1FAE5] font-semibold text-[#065F46]'
                                : 'border-slate-200 bg-white text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52]'
                            }`}
                            title={`Use named range ${nr.name}`}
                          >
                            {nr.name}
                          </button>
                        );
                      })}
                    </div>
                  )}
                  <div className="flex flex-wrap items-center justify-between gap-2 pt-0.5">
                    {activeNamedRef ? (
                      <span className="inline-flex h-6 items-center rounded border border-[#0D6E52]/30 bg-[#ECFDF5] px-2 text-[10px] font-medium text-[#065F46]">
                        Named range
                      </span>
                    ) : (
                      <div className="flex items-center gap-2">
                        <button
                          type="button"
                          onClick={() => {
                            const nextLock = !draft.refLockRow;
                            setDraft((prev) => ({ ...prev, refLockRow: nextLock }));
                            if (liveRefParsed) {
                              const prefix =
                                liveRefParsed.sheetId && liveRefParsed.sheetId !== sheet.id
                                  ? (() => {
                                      const s = workbook?.sheets.find(
                                        (sh) => sh.id === liveRefParsed.sheetId,
                                      );
                                      return s ? formatSheetRefPrefix(s.name) : '';
                                    })()
                                  : '';
                              setRefText(
                                `${prefix}${formatCellRefWithLocks(
                                  liveRefParsed.addr,
                                  nextLock,
                                  draft.refLockCol,
                                )}`,
                              );
                            }
                          }}
                          className={`inline-flex h-6 items-center gap-1 rounded border px-2 text-[10px] font-medium cursor-pointer ${
                            draft.refLockRow
                              ? 'border-[#0D6E52] bg-[#D1FAE5] text-[#065F46]'
                              : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-100'
                          }`}
                        >
                          {draft.refLockRow ? <Lock className="h-3 w-3" /> : <Unlock className="h-3 w-3" />}
                          {draft.refLockRow ? 'Row locked ($)' : 'Carries down rows'}
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            const nextLock = !draft.refLockCol;
                            setDraft((prev) => ({ ...prev, refLockCol: nextLock }));
                            if (liveRefParsed) {
                              const prefix =
                                liveRefParsed.sheetId && liveRefParsed.sheetId !== sheet.id
                                  ? (() => {
                                      const s = workbook?.sheets.find(
                                        (sh) => sh.id === liveRefParsed.sheetId,
                                      );
                                      return s ? formatSheetRefPrefix(s.name) : '';
                                    })()
                                  : '';
                              setRefText(
                                `${prefix}${formatCellRefWithLocks(
                                  liveRefParsed.addr,
                                  draft.refLockRow,
                                  nextLock,
                                )}`,
                              );
                            }
                          }}
                          className={`inline-flex h-6 items-center gap-1 rounded border px-2 text-[10px] font-medium cursor-pointer ${
                            draft.refLockCol
                              ? 'border-[#0D6E52] bg-[#D1FAE5] text-[#065F46]'
                              : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-100'
                          }`}
                        >
                          {draft.refLockCol ? <Lock className="h-3 w-3" /> : <Unlock className="h-3 w-3" />}
                          {draft.refLockCol ? 'Column locked ($)' : 'Carries across cols'}
                        </button>
                      </div>
                    )}
                    {liveComparePreview && (
                      <span className="font-mono text-[10px] text-[#065F46]">
                        {liveComparePreview}
                      </span>
                    )}
                  </div>
                </div>
              )}

              {(draft.kind === 'duplicate-rows' ||
                draft.kind === 'duplicate-values' ||
                draft.kind === 'unique-values') && (
                <div className="rounded-lg border border-slate-200 bg-slate-50/70 px-3 py-2 text-[11px] text-slate-600">
                  {draft.kind === 'duplicate-rows'
                    ? 'Highlights every cell in any row whose combined values across the selected range match another non-blank row.'
                    : draft.kind === 'duplicate-values'
                      ? 'Highlights every non-blank cell whose value appears more than once in the selected range.'
                      : 'Highlights every non-blank cell whose value appears exactly once in the selected range.'}
                </div>
              )}

              {draft.kind === 'color-scale' && draft.colorScale && (
                <div className="rounded-lg border border-slate-200 bg-slate-50/70 p-3 space-y-2.5">
                  <span className="block text-[11px] font-medium text-slate-600">
                    Gradient preset
                  </span>
                  <div className="grid grid-cols-2 sm:grid-cols-3 gap-1.5">
                    {COLOR_SCALE_PRESETS.map((preset) => {
                      const active = draft.colorScale?.preset === preset.id;
                      const bg = preset.midColor
                        ? `linear-gradient(to right, ${preset.minColor}, ${preset.midColor}, ${preset.maxColor})`
                        : `linear-gradient(to right, ${preset.minColor}, ${preset.maxColor})`;
                      return (
                        <button
                          key={preset.id}
                          type="button"
                          onClick={() =>
                            setDraft((prev) => ({
                              ...prev,
                              colorScale: {
                                preset: preset.id,
                                minColor: preset.minColor,
                                midColor: preset.midColor,
                                maxColor: preset.maxColor,
                              },
                            }))
                          }
                          className={`flex flex-col gap-1 rounded-md border p-1.5 text-left cursor-pointer ${
                            active
                              ? 'border-[#0D6E52] bg-[#ECFDF5]'
                              : 'border-slate-200 bg-white hover:border-slate-300'
                          }`}
                        >
                          <span
                            className="h-4 w-full rounded-sm border border-slate-300/60"
                            style={{ background: bg }}
                          />
                          <span className="text-[10px] font-medium text-slate-700 truncate">
                            {preset.label}
                          </span>
                        </button>
                      );
                    })}
                  </div>
                </div>
              )}

              {draft.kind === 'data-bar' && draft.dataBar && (
                <div className="rounded-lg border border-slate-200 bg-slate-50/70 p-3 space-y-2.5">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <span className="text-[11px] font-medium text-slate-600">Bar color</span>
                    <label className="inline-flex items-center gap-1.5 text-[11px] text-slate-600 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={draft.dataBar.gradient !== false}
                        onChange={(e) =>
                          setDraft((prev) => ({
                            ...prev,
                            dataBar: { ...(prev.dataBar ?? { color: '#10B981' }), gradient: e.target.checked },
                          }))
                        }
                        className="accent-[#0D6E52]"
                      />
                      Gradient fill
                    </label>
                  </div>
                  <div className="flex flex-wrap gap-1.5">
                    {DATA_BAR_COLOR_PRESETS.map((preset) => {
                      const active = draft.dataBar?.color === preset.color;
                      return (
                        <button
                          key={preset.label}
                          type="button"
                          onClick={() =>
                            setDraft((prev) => ({
                              ...prev,
                              dataBar: {
                                ...(prev.dataBar ?? {}),
                                color: preset.color,
                                negativeColor: preset.negativeColor,
                              },
                            }))
                          }
                          className={`inline-flex items-center gap-1.5 rounded-md border px-2 py-1 text-[11px] font-medium cursor-pointer ${
                            active
                              ? 'border-[#0D6E52] bg-[#ECFDF5] text-[#065F46]'
                              : 'border-slate-200 bg-white text-slate-700 hover:border-slate-300'
                          }`}
                        >
                          <span
                            className="h-3 w-4 rounded-[2px]"
                            style={{ backgroundColor: preset.color }}
                          />
                          {preset.label}
                        </button>
                      );
                    })}
                  </div>
                  <div className="grid grid-cols-2 gap-2 pt-1">
                    <div>
                      <label className="mb-1 block text-[10px] font-medium text-slate-500">
                        Min bound (optional)
                      </label>
                      <input
                        type="number"
                        value={draft.dataBar.min ?? ''}
                        onChange={(e) =>
                          setDraft((prev) => ({
                            ...prev,
                            dataBar: {
                              ...(prev.dataBar ?? { color: '#10B981' }),
                              min: e.target.value === '' ? undefined : Number(e.target.value),
                            },
                          }))
                        }
                        placeholder="Auto"
                        className="h-7 w-full rounded border border-slate-300 bg-white px-2 text-xs focus:border-[#0D6E52] focus:outline-none"
                      />
                    </div>
                    <div>
                      <label className="mb-1 block text-[10px] font-medium text-slate-500">
                        Max bound (optional)
                      </label>
                      <input
                        type="number"
                        value={draft.dataBar.max ?? ''}
                        onChange={(e) =>
                          setDraft((prev) => ({
                            ...prev,
                            dataBar: {
                              ...(prev.dataBar ?? { color: '#10B981' }),
                              max: e.target.value === '' ? undefined : Number(e.target.value),
                            },
                          }))
                        }
                        placeholder="Auto"
                        className="h-7 w-full rounded border border-slate-300 bg-white px-2 text-xs focus:border-[#0D6E52] focus:outline-none"
                      />
                    </div>
                  </div>
                </div>
              )}

              {/* Highlight style picker */}
              {needsHighlightStyle && (
                <div className="space-y-2">
                  <label className="block text-[11px] font-semibold text-slate-700">
                    Formatting style
                  </label>
                  <div className="flex flex-wrap gap-1.5">
                    {CF_STYLE_PRESETS.map((preset) => (
                      <button
                        key={preset.id}
                        type="button"
                        onClick={() => setDraft((prev) => ({ ...prev, style: { ...preset.style } }))}
                        className="inline-flex h-7 items-center rounded-md border border-slate-200 px-2 text-[11px] hover:border-[#0D6E52] cursor-pointer"
                        style={{
                          backgroundColor: preset.style.bg ?? '#FFFFFF',
                          color: preset.style.color ?? '#0F172A',
                          fontWeight: preset.style.bold ? 700 : 500,
                        }}
                      >
                        {preset.label}
                      </button>
                    ))}
                  </div>
                  <div className="flex flex-wrap items-center gap-3 pt-1">
                    <label className="inline-flex items-center gap-1.5 text-[11px] text-slate-600">
                      Fill
                      <input
                        type="color"
                        value={draft.style?.bg ?? '#FFFFFF'}
                        onChange={(e) => updateDraftStyle({ bg: e.target.value })}
                        className="h-6 w-7 cursor-pointer rounded border border-slate-300 bg-white p-0.5"
                      />
                      {draft.style?.bg && (
                        <button
                          type="button"
                          onClick={() => updateDraftStyle({ bg: undefined })}
                          className="text-[10px] text-slate-400 hover:text-slate-700 cursor-pointer"
                        >
                          None
                        </button>
                      )}
                    </label>
                    <label className="inline-flex items-center gap-1.5 text-[11px] text-slate-600">
                      Text
                      <input
                        type="color"
                        value={draft.style?.color ?? '#0F172A'}
                        onChange={(e) => updateDraftStyle({ color: e.target.value })}
                        className="h-6 w-7 cursor-pointer rounded border border-slate-300 bg-white p-0.5"
                      />
                    </label>
                    <button
                      type="button"
                      onClick={() => updateDraftStyle({ bold: !draft.style?.bold })}
                      className={`inline-flex h-7 w-7 items-center justify-center rounded border cursor-pointer ${
                        draft.style?.bold
                          ? 'border-[#0D6E52] bg-[#D1FAE5] text-[#065F46]'
                          : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-100'
                      }`}
                      aria-label="Bold"
                      title="Bold"
                    >
                      <Bold className="h-3.5 w-3.5" />
                    </button>
                    <button
                      type="button"
                      onClick={() => updateDraftStyle({ italic: !draft.style?.italic })}
                      className={`inline-flex h-7 w-7 items-center justify-center rounded border cursor-pointer ${
                        draft.style?.italic
                          ? 'border-[#0D6E52] bg-[#D1FAE5] text-[#065F46]'
                          : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-100'
                      }`}
                      aria-label="Italic"
                      title="Italic"
                    >
                      <Italic className="h-3.5 w-3.5" />
                    </button>
                    <span
                      className="ml-auto inline-flex h-7 items-center rounded border border-slate-200 px-3 text-xs tabular-nums"
                      style={{
                        backgroundColor: draft.style?.bg ?? '#FFFFFF',
                        color: draft.style?.color ?? '#0F172A',
                        fontWeight: draft.style?.bold ? 700 : 400,
                        fontStyle: draft.style?.italic ? 'italic' : 'normal',
                      }}
                    >
                      Preview 1,234
                    </span>
                  </div>
                </div>
              )}

              {error && (
                <div className="rounded-md border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-700">
                  {error}
                </div>
              )}
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="flex items-center justify-end gap-2 border-t border-slate-200 bg-slate-50 px-4 py-2.5">
          {editorMode === 'list' ? (
            <button
              type="button"
              onClick={onClose}
              className="h-8 rounded-md border border-slate-200 bg-white px-3.5 text-xs font-medium text-slate-700 hover:bg-slate-100 cursor-pointer"
            >
              Done
            </button>
          ) : (
            <>
              <button
                type="button"
                onClick={() => {
                  setEditorMode('list');
                  setError(null);
                }}
                className="h-8 rounded-md border border-slate-200 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-100 cursor-pointer"
              >
                Back
              </button>
              <button
                type="button"
                onClick={handleSave}
                className="h-8 rounded-md bg-[#0D6E52] px-4 text-xs font-semibold text-white hover:bg-[#065F46] cursor-pointer"
              >
                {editorMode === 'edit' ? 'Save rule' : 'Add rule'}
              </button>
            </>
          )}
        </div>
      </div>
    </div>
  );
};
