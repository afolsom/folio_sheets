import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  ArrowDownZA,
  ArrowUpAZ,
  BarChart3,
  Bold,
  BookOpen,
  Check,
  ChevronDown,
  ChevronDownSquare,
  Eraser,
  Eye,
  FileCode2,
  Filter,
  FunctionSquare,
  Grid,
  Grid3X3,
  Italic,
  Link2,
  MessageSquare,
  Minus,
  PaintBucket,
  Palette,
  PanelLeft,
  Pin,
  Plus,
  Redo2,
  Rows3,
  Columns3,
  Search,
  Shield,
  StickyNote,
  Strikethrough,
  Table2,
  TableCellsMerge,
  TableCellsSplit,
  TableProperties,
  Tag,
  Trash2,
  Type,
  Underline,
  Undo2,
  WrapText,
} from 'lucide-react';
import React, { useEffect, useRef, useState } from 'react';
import { colIndexToLetter } from '../spreadsheet/formulaEngine';
import type { BorderPreset, CellStyle, HorizontalAlign, NumberFormatType } from '../spreadsheet/types';

interface FormatToolbarProps {
  activeStyle: CellStyle;
  canUndo: boolean;
  canRedo: boolean;
  frozenRows: number;
  frozenCols: number;
  activeRow: number;
  activeCol: number;
  maxRows: number;
  maxCols: number;
  onUndo: () => void;
  onRedo: () => void;
  onToggleStyle: (key: 'bold' | 'italic' | 'underline' | 'strikethrough' | 'wrap') => void;
  onSetAlign: (align: HorizontalAlign) => void;
  onSetColor: (color: string | undefined) => void;
  onSetBg: (bg: string | undefined) => void;
  onSetBorders: (preset: BorderPreset) => void;
  onSetNumFormat: (fmt: NumberFormatType) => void;
  onAdjustDecimals: (delta: number) => void;
  onClearFormat: () => void;
  canMergeCells: boolean;
  isMergedSelection: boolean;
  onToggleMerge: () => void;
  onSortCol: (asc: boolean) => void;
  onInsertRow: () => void;
  onDeleteRow: () => void;
  onInsertCol: () => void;
  onDeleteCol: () => void;
  selectedRowCount?: number;
  selectedColCount?: number;
  onSetFreeze: (rows: number, cols: number) => void;
  filterActive: boolean;
  filterCount: number;
  filterRangeLabel?: string | null;
  onToggleFilter: () => void;
  activeTableName?: string | null;
  tableCount?: number;
  onOpenTables: () => void;
  onOpenFind: () => void;
  chartCount: number;
  onOpenCharts: () => void;
  activePivotName?: string | null;
  pivotCount?: number;
  onOpenPivot: () => void;
  textBoxCount?: number;
  onAddTextBox?: () => void;
  dropdownCount?: number;
  dropdownManagerOpen?: boolean;
  onToggleDropdownManager?: (anchorRect?: DOMRect) => void;
  namedRangeCount?: number;
  namedFunctionCount?: number;
  onOpenNameManager?: () => void;
  conditionalFormatCount?: number;
  onOpenConditionalFormatting?: () => void;
  commentCount?: number;
  commentsPanelOpen?: boolean;
  onToggleCommentsPanel?: () => void;
  hasActiveLink?: boolean;
  onOpenLink?: () => void;
  onOpenSqlFileModal?: () => void;
  onOpenFunctionDocs: () => void;
  showGridlines?: boolean;
  showHeaders?: boolean;
  showFormulaBar?: boolean;
  sidebarOpen?: boolean;
  zoom?: number;
  onToggleGridlines?: () => void;
  onToggleHeaders?: () => void;
  onToggleFormulaBar?: () => void;
  onToggleSidebar?: () => void;
  onSetZoom?: (zoom: number) => void;
  onResetView?: () => void;
  protectionCount?: number;
  onOpenProtections?: () => void;
}

// Shared 10-column × 7-row palette used identically for both Cell Fill and Text Color
const COLOR_PALETTE: { label: string; value: string }[][] = [
  // Row 0: Neutrals (white to black)
  [
    { label: 'White', value: '#FFFFFF' },
    { label: 'Snow', value: '#F8FAFC' },
    { label: 'Light gray', value: '#F1F5F9' },
    { label: 'Silver', value: '#E2E8F0' },
    { label: 'Cool gray', value: '#CBD5E1' },
    { label: 'Gray', value: '#94A3B8' },
    { label: 'Muted slate', value: '#64748B' },
    { label: 'Slate', value: '#475569' },
    { label: 'Charcoal', value: '#1E293B' },
    { label: 'Black', value: '#000000' },
  ],
  // Row 1: Vivid primaries & accents
  [
    { label: 'Red', value: '#DC2626' },
    { label: 'Orange', value: '#EA580C' },
    { label: 'Amber', value: '#D97706' },
    { label: 'Yellow', value: '#CA8A04' },
    { label: 'Lime', value: '#65A30D' },
    { label: 'Emerald', value: '#059669' },
    { label: 'Teal', value: '#0D9488' },
    { label: 'Blue', value: '#2563EB' },
    { label: 'Indigo', value: '#4F46E5' },
    { label: 'Purple', value: '#9333EA' },
  ],
  // Row 2: Ultra-light tints (great for cell fills)
  [
    { label: 'Rose tint', value: '#FEF2F2' },
    { label: 'Orange tint', value: '#FFF7ED' },
    { label: 'Amber tint', value: '#FFFBEB' },
    { label: 'Cream', value: '#FEFCE8' },
    { label: 'Lime tint', value: '#F7FEE7' },
    { label: 'Mint tint', value: '#ECFDF5' },
    { label: 'Teal tint', value: '#F0FDFA' },
    { label: 'Sky tint', value: '#EFF6FF' },
    { label: 'Indigo tint', value: '#EEF2FF' },
    { label: 'Lavender tint', value: '#FAF5FF' },
  ],
  // Row 3: Soft pastel fills
  [
    { label: 'Soft red', value: '#FEE2E2' },
    { label: 'Soft orange', value: '#FFEDD5' },
    { label: 'Soft amber', value: '#FEF3C7' },
    { label: 'Soft yellow', value: '#FEF9C3' },
    { label: 'Soft lime', value: '#ECFCCB' },
    { label: 'Soft emerald', value: '#D1FAE5' },
    { label: 'Soft teal', value: '#CCFBF1' },
    { label: 'Soft blue', value: '#DBEAFE' },
    { label: 'Soft indigo', value: '#E0E7FF' },
    { label: 'Soft purple', value: '#F3E8FF' },
  ],
  // Row 4: Light-medium highlights
  [
    { label: 'Light red', value: '#FCA5A5' },
    { label: 'Light orange', value: '#FDBA74' },
    { label: 'Light amber', value: '#FCD34D' },
    { label: 'Light yellow', value: '#FDE047' },
    { label: 'Light lime', value: '#BEF264' },
    { label: 'Light emerald', value: '#6EE7B7' },
    { label: 'Light teal', value: '#5EEAD4' },
    { label: 'Light blue', value: '#93C5FD' },
    { label: 'Light indigo', value: '#A5B4FC' },
    { label: 'Light purple', value: '#D8B4FE' },
  ],
  // Row 5: Strong midtones (readable labels & accents)
  [
    { label: 'Crimson', value: '#B91C1C' },
    { label: 'Burnt orange', value: '#C2410C' },
    { label: 'Ochre', value: '#B45309' },
    { label: 'Gold', value: '#A16207' },
    { label: 'Moss', value: '#4D7C0F' },
    { label: 'Deep emerald', value: '#047857' },
    { label: 'Deep teal', value: '#0F766E' },
    { label: 'Royal blue', value: '#1D4ED8' },
    { label: 'Deep indigo', value: '#4338CA' },
    { label: 'Violet', value: '#7E22CE' },
  ],
  // Row 6: Deep darks (crisp text & high-contrast fills)
  [
    { label: 'Dark red', value: '#7F1D1D' },
    { label: 'Dark orange', value: '#7C2D12' },
    { label: 'Dark amber', value: '#78350F' },
    { label: 'Dark gold', value: '#713F12' },
    { label: 'Dark olive', value: '#365314' },
    { label: 'Forest', value: '#064E3B' },
    { label: 'Dark teal', value: '#134E4A' },
    { label: 'Navy', value: '#1E3A8A' },
    { label: 'Midnight indigo', value: '#312E81' },
    { label: 'Plum', value: '#581C87' },
  ],
];

const CUSTOM_COLORS_KEY = 'foliosheets-custom-colors';

function loadRecentCustomColors(): string[] {
  if (typeof window === 'undefined') return [];
  try {
    const raw = window.localStorage.getItem(CUSTOM_COLORS_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    return parsed
      .filter((c): c is string => typeof c === 'string' && /^#[0-9a-fA-F]{6}$/.test(c))
      .slice(0, 10);
  } catch {
    return [];
  }
}

function saveRecentCustomColors(colors: string[]): void {
  try {
    window.localStorage.setItem(CUSTOM_COLORS_KEY, JSON.stringify(colors.slice(0, 10)));
  } catch {
    // Ignore storage errors
  }
}

function isLightHex(hex: string): boolean {
  const clean = hex.replace('#', '');
  if (clean.length !== 6) return true;
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  return (r * 299 + g * 587 + b * 114) / 1000 > 165;
}

function normalizeHexInput(raw: string): string | null {
  const trimmed = raw.trim().replace(/^#/, '');
  if (/^[0-9a-fA-F]{3}$/.test(trimmed)) {
    const expanded = trimmed
      .split('')
      .map((ch) => ch + ch)
      .join('');
    return `#${expanded.toUpperCase()}`;
  }
  if (/^[0-9a-fA-F]{6}$/.test(trimmed)) {
    return `#${trimmed.toUpperCase()}`;
  }
  return null;
}

interface ColorPickerPopoverProps {
  title: string;
  resetLabel: string;
  resetSwatchBg: string;
  selectedColor: string | undefined;
  recentColors: string[];
  position: { top: number; left: number };
  onSelect: (color: string | undefined) => void;
  onAddRecent: (hex: string) => void;
}

const ColorPickerPopover: React.FC<ColorPickerPopoverProps> = ({
  title,
  resetLabel,
  resetSwatchBg,
  selectedColor,
  recentColors,
  position,
  onSelect,
  onAddRecent,
}) => {
  const [hexDraft, setHexDraft] = useState(selectedColor ? selectedColor.toUpperCase() : '#0D6E52');
  const normSelected = selectedColor ? selectedColor.toUpperCase() : '';

  const applyCustom = (hex: string) => {
    const normalized = normalizeHexInput(hex);
    if (!normalized) return;
    onAddRecent(normalized);
    onSelect(normalized);
  };

  return (
    <div
      className="fixed z-40 w-[264px] max-w-[calc(100vw-24px)] rounded-xl border border-slate-200 bg-white p-2.5 shadow-xl"
      style={{ top: position.top, left: position.left }}
      onMouseDown={(e) => e.stopPropagation()}
      onTouchStart={(e) => e.stopPropagation()}
    >
      {/* Header + Reset */}
      <div className="mb-2 flex items-center justify-between gap-2 px-0.5">
        <span className="text-[11px] font-semibold text-slate-600">{title}</span>
        <button
          type="button"
          onClick={() => onSelect(undefined)}
          className="inline-flex items-center gap-1.5 rounded-md border border-slate-200 px-2 py-0.5 text-[11px] font-medium text-slate-600 hover:border-slate-300 hover:bg-slate-100 hover:text-slate-900 cursor-pointer"
        >
          <span
            className="h-3 w-3 rounded-[3px] border border-slate-300"
            style={{ backgroundColor: resetSwatchBg }}
          />
          {resetLabel}
        </button>
      </div>

      {/* 10 × 7 Shared Palette Grid */}
      <div className="space-y-1">
        {COLOR_PALETTE.map((row, rowIdx) => (
          <div key={rowIdx} className="grid grid-cols-10 gap-1">
            {row.map((swatch) => {
              const isSelected = normSelected === swatch.value.toUpperCase();
              const checkColor = isLightHex(swatch.value) ? '#0F172A' : '#FFFFFF';
              return (
                <button
                  key={swatch.value}
                  type="button"
                  title={`${swatch.label} (${swatch.value})`}
                  aria-label={`${swatch.label} (${swatch.value})`}
                  onClick={() => onSelect(swatch.value)}
                  className={`flex aspect-square w-full items-center justify-center rounded-[4px] border transition-transform hover:scale-110 cursor-pointer ${
                    isSelected
                      ? 'border-[#0D6E52] ring-2 ring-[#0D6E52]/35'
                      : 'border-slate-300/70'
                  }`}
                  style={{ backgroundColor: swatch.value }}
                >
                  {isSelected && <Check className="h-3 w-3" style={{ color: checkColor }} />}
                </button>
              );
            })}
          </div>
        ))}
      </div>

      {/* Recent Custom Colors */}
      {recentColors.length > 0 && (
        <div className="mt-2.5 border-t border-slate-100 pt-2">
          <div className="mb-1 px-0.5 text-[10px] font-semibold uppercase tracking-wide text-slate-400">
            Custom
          </div>
          <div className="grid grid-cols-10 gap-1">
            {recentColors.map((hex) => {
              const isSelected = normSelected === hex.toUpperCase();
              const checkColor = isLightHex(hex) ? '#0F172A' : '#FFFFFF';
              return (
                <button
                  key={hex}
                  type="button"
                  title={hex}
                  aria-label={`Custom color ${hex}`}
                  onClick={() => onSelect(hex)}
                  className={`flex aspect-square w-full items-center justify-center rounded-[4px] border transition-transform hover:scale-110 cursor-pointer ${
                    isSelected
                      ? 'border-[#0D6E52] ring-2 ring-[#0D6E52]/35'
                      : 'border-slate-300/80'
                  }`}
                  style={{ backgroundColor: hex }}
                >
                  {isSelected && <Check className="h-3 w-3" style={{ color: checkColor }} />}
                </button>
              );
            })}
          </div>
        </div>
      )}

      {/* Custom Hex & Native Color Picker */}
      <form
        className="mt-2.5 flex items-center gap-1.5 border-t border-slate-100 pt-2"
        onSubmit={(e) => {
          e.preventDefault();
          applyCustom(hexDraft);
        }}
      >
        <input
          type="color"
          value={normalizeHexInput(hexDraft) ?? '#0D6E52'}
          onChange={(e) => setHexDraft(e.target.value.toUpperCase())}
          aria-label="Pick custom color"
          className="h-7 w-7 shrink-0 cursor-pointer rounded border border-slate-300 bg-white p-0.5"
        />
        <input
          type="text"
          value={hexDraft}
          onChange={(e) => setHexDraft(e.target.value.toUpperCase())}
          placeholder="#0D6E52"
          maxLength={7}
          aria-label="Custom hex color code"
          className="min-w-0 flex-1 rounded-md border border-slate-200 bg-slate-50 px-2 py-1 font-mono text-base sm:text-xs text-slate-800 focus:border-[#0D6E52] focus:bg-white focus:outline-none"
        />
        <button
          type="submit"
          disabled={!normalizeHexInput(hexDraft)}
          className="shrink-0 rounded-md bg-[#0D6E52] px-2.5 py-1 text-xs font-semibold text-white hover:bg-[#0A5842] disabled:opacity-40 cursor-pointer"
        >
          Apply
        </button>
      </form>
    </div>
  );
};

const NUM_FORMATS: { value: NumberFormatType; label: string }[] = [
  { value: 'auto', label: 'Auto' },
  { value: 'number', label: '1,234.56' },
  { value: 'integer', label: '1,235' },
  { value: 'currency', label: '$ Currency' },
  { value: 'percent', label: '% Percent' },
  { value: 'date', label: 'Date' },
  { value: 'datetime', label: 'Date & Time' },
  { value: 'time', label: 'Time' },
  { value: 'timestamp', label: 'Timestamp' },
  { value: 'text', label: 'Plain text' },
];

export const FormatToolbar: React.FC<FormatToolbarProps> = React.memo(({
  activeStyle,
  canUndo,
  canRedo,
  frozenRows,
  frozenCols,
  activeRow,
  activeCol,
  maxRows,
  maxCols,
  onUndo,
  onRedo,
  onToggleStyle,
  onSetAlign,
  onSetColor,
  onSetBg,
  onSetBorders,
  onSetNumFormat,
  onAdjustDecimals,
  onClearFormat,
  canMergeCells,
  isMergedSelection,
  onToggleMerge,
  onSortCol,
  onInsertRow,
  onDeleteRow,
  onInsertCol,
  onDeleteCol,
  selectedRowCount = 1,
  selectedColCount = 1,
  onSetFreeze,
  filterActive,
  filterCount,
  filterRangeLabel = null,
  onToggleFilter,
  activeTableName,
  tableCount,
  onOpenTables,
  onOpenFind,
  chartCount,
  onOpenCharts,
  activePivotName = null,
  pivotCount = 0,
  onOpenPivot,
  textBoxCount = 0,
  onAddTextBox,
  dropdownCount = 0,
  dropdownManagerOpen = false,
  onToggleDropdownManager,
  namedRangeCount = 0,
  namedFunctionCount = 0,
  onOpenNameManager,
  conditionalFormatCount = 0,
  onOpenConditionalFormatting,
  commentCount = 0,
  commentsPanelOpen = false,
  onToggleCommentsPanel,
  hasActiveLink = false,
  onOpenLink,
  onOpenSqlFileModal,
  onOpenFunctionDocs,
  showGridlines = true,
  showHeaders = true,
  showFormulaBar = true,
  sidebarOpen = true,
  zoom = 100,
  onToggleGridlines,
  onToggleHeaders,
  onToggleFormulaBar,
  onToggleSidebar,
  onSetZoom,
  onResetView,
  protectionCount = 0,
  onOpenProtections,
}) => {
  const [openMenu, setOpenMenu] = useState<
    'text' | 'fill' | 'border' | 'align' | 'freeze' | 'view' | 'filter-sort' | 'rows' | null
  >(null);
  const [menuPos, setMenuPos] = useState<{ top: number; left: number }>({ top: 96, left: 16 });
  const [recentColors, setRecentColors] = useState<string[]>(() => loadRecentCustomColors());
  const barRef = useRef<HTMLDivElement>(null);

  const maxFreezeRows = Math.max(0, maxRows - 1);
  const maxFreezeCols = Math.max(0, maxCols - 1);
  const clampedFrozenRows = Math.max(0, Math.min(frozenRows, maxFreezeRows));
  const clampedFrozenCols = Math.max(0, Math.min(frozenCols, maxFreezeCols));
  const hasFreeze = clampedFrozenRows > 0 || clampedFrozenCols > 0;
  const targetRowFreeze = Math.max(0, Math.min(activeRow + 1, maxFreezeRows));
  const targetColFreeze = Math.max(0, Math.min(activeCol + 1, maxFreezeCols));
  const activeColLetter = colIndexToLetter(activeCol);
  const freezeSummaryShort = (() => {
    const parts: string[] = [];
    if (clampedFrozenRows > 0) {
      parts.push(clampedFrozenRows === 1 ? 'R1' : `R1–${clampedFrozenRows}`);
    }
    if (clampedFrozenCols > 0) {
      parts.push(
        clampedFrozenCols === 1 ? 'A' : `A–${colIndexToLetter(clampedFrozenCols - 1)}`,
      );
    }
    return parts.length > 0 ? parts.join(' · ') : 'None';
  })();
  const freezeTitle = (() => {
    const parts: string[] = [];
    if (clampedFrozenRows > 0) {
      parts.push(clampedFrozenRows === 1 ? 'Row 1' : `Rows 1–${clampedFrozenRows}`);
    }
    if (clampedFrozenCols > 0) {
      parts.push(
        clampedFrozenCols === 1
          ? 'Col A'
          : `Cols A–${colIndexToLetter(clampedFrozenCols - 1)}`,
      );
    }
    return parts.length > 0 ? `Frozen: ${parts.join(', ')}` : 'Freeze rows and columns';
  })();

  const hasCustomView =
    zoom !== 100 || !showGridlines || !showHeaders || !showFormulaBar;
  const hasViewMenu = Boolean(
    onToggleGridlines ||
      onToggleHeaders ||
      onToggleFormulaBar ||
      onToggleSidebar ||
      onSetZoom,
  );

  const toggleAnchoredMenu = (
    name: 'text' | 'fill' | 'border' | 'align' | 'freeze' | 'view' | 'filter-sort' | 'rows',
    e: React.MouseEvent<HTMLButtonElement>,
    estWidth = 264,
  ) => {
    if (openMenu === name) {
      setOpenMenu(null);
      return;
    }
    const rect = e.currentTarget.getBoundingClientRect();
    const maxLeft = Math.max(12, window.innerWidth - estWidth - 12);
    setMenuPos({
      top: Math.round(rect.bottom + 4),
      left: Math.round(Math.max(12, Math.min(rect.left, maxLeft))),
    });
    setOpenMenu(name);
  };

  const handleAddRecentColor = (hex: string) => {
    setRecentColors((prev) => {
      const upper = hex.toUpperCase();
      const next = [upper, ...prev.filter((c) => c.toUpperCase() !== upper)].slice(0, 10);
      saveRecentCustomColors(next);
      return next;
    });
  };

  useEffect(() => {
    const close = (e: MouseEvent | TouchEvent) => {
      if (barRef.current && !barRef.current.contains(e.target as Node)) {
        setOpenMenu(null);
      }
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setOpenMenu(null);
    };
    if (openMenu) {
      document.addEventListener('mousedown', close);
      document.addEventListener('touchstart', close);
      document.addEventListener('keydown', onKey);
      return () => {
        document.removeEventListener('mousedown', close);
        document.removeEventListener('touchstart', close);
        document.removeEventListener('keydown', onKey);
      };
    }
  }, [openMenu]);

  const btnBase =
    'inline-flex h-9 w-9 sm:h-7 sm:w-7 shrink-0 items-center justify-center rounded-md text-slate-700 transition-colors hover:bg-slate-200/80 active:bg-slate-200 disabled:opacity-35 disabled:pointer-events-none cursor-pointer';
  const btnActive = 'bg-[#D1FAE5] text-[#065F46] hover:bg-[#A7F3D0]';
  const divider = 'mx-1 h-5 sm:h-4 w-px shrink-0 bg-slate-200';

  return (
    <div
      ref={barRef}
      className="relative flex flex-col border-b border-slate-200 bg-slate-50"
    >
      {/* Row 1: Formatting & Sheet Controls */}
      <div className="flex items-center gap-0.5 overflow-x-auto no-scrollbar px-2 py-1">
      {/* Undo / Redo */}
      <button type="button" onClick={onUndo} disabled={!canUndo} className={btnBase} title="Undo (Ctrl+Z)" aria-label="Undo">
        <Undo2 className="h-3.5 w-3.5" />
      </button>
      <button type="button" onClick={onRedo} disabled={!canRedo} className={btnBase} title="Redo (Ctrl+Y)" aria-label="Redo">
        <Redo2 className="h-3.5 w-3.5" />
      </button>

      <span className={divider} />

      {/* Number Format */}
      <select
        value={activeStyle.numFormat ?? 'auto'}
        onChange={(e) => onSetNumFormat(e.target.value as NumberFormatType)}
        className="h-9 sm:h-7 shrink-0 rounded-md border border-slate-200 bg-white px-2 text-xs font-medium text-slate-700 focus:border-[#0D6E52] focus:outline-none cursor-pointer"
        aria-label="Number format"
      >
        {NUM_FORMATS.map((f) => (
          <option key={f.value} value={f.value}>
            {f.label}
          </option>
        ))}
      </select>
      <button
        type="button"
        onClick={() => onAdjustDecimals(-1)}
        className="inline-flex h-9 px-2.5 sm:h-7 sm:px-1.5 shrink-0 items-center justify-center rounded-md text-xs sm:text-[11px] font-mono font-medium text-slate-700 hover:bg-slate-200/80 active:bg-slate-200 cursor-pointer"
        title="Decrease decimal places"
      >
        .0
      </button>
      <button
        type="button"
        onClick={() => onAdjustDecimals(1)}
        className="inline-flex h-9 px-2.5 sm:h-7 sm:px-1.5 shrink-0 items-center justify-center rounded-md text-xs sm:text-[11px] font-mono font-medium text-slate-700 hover:bg-slate-200/80 active:bg-slate-200 cursor-pointer"
        title="Increase decimal places"
      >
        .00
      </button>

      <span className={divider} />

      {/* Text Styles */}
      <button
        type="button"
        onClick={() => onToggleStyle('bold')}
        className={`${btnBase} ${activeStyle.bold ? btnActive : ''}`}
        title="Bold (Ctrl+B)"
        aria-label="Bold"
      >
        <Bold className="h-3.5 w-3.5" />
      </button>
      <button
        type="button"
        onClick={() => onToggleStyle('italic')}
        className={`${btnBase} ${activeStyle.italic ? btnActive : ''}`}
        title="Italic (Ctrl+I)"
        aria-label="Italic"
      >
        <Italic className="h-3.5 w-3.5" />
      </button>
      <button
        type="button"
        onClick={() => onToggleStyle('underline')}
        className={`${btnBase} ${activeStyle.underline ? btnActive : ''}`}
        title="Underline (Ctrl+U)"
        aria-label="Underline"
      >
        <Underline className="h-3.5 w-3.5" />
      </button>
      <button
        type="button"
        onClick={() => onToggleStyle('strikethrough')}
        className={`${btnBase} ${activeStyle.strikethrough ? btnActive : ''}`}
        title="Strikethrough"
        aria-label="Strikethrough"
      >
        <Strikethrough className="h-3.5 w-3.5" />
      </button>

      {/* Text Color */}
      <button
        type="button"
        onClick={(e) => toggleAnchoredMenu('text', e, 264)}
        className={`${btnBase} flex-col gap-0 ${openMenu === 'text' ? 'bg-slate-200' : ''}`}
        title="Text color"
        aria-label="Text color"
      >
        <Type className="h-3 w-3" />
        <span className="h-0.5 w-3.5 rounded-full" style={{ backgroundColor: activeStyle.color || '#0F172A' }} />
      </button>

      {/* Fill Color */}
      <button
        type="button"
        onClick={(e) => toggleAnchoredMenu('fill', e, 264)}
        className={`${btnBase} flex-col gap-0 ${openMenu === 'fill' ? 'bg-slate-200' : ''}`}
        title="Cell fill color"
        aria-label="Cell fill color"
      >
        <PaintBucket className="h-3 w-3" />
        <span
          className="h-0.5 w-3.5 rounded-full border border-slate-300"
          style={{ backgroundColor: activeStyle.bg || '#FFFFFF' }}
        />
      </button>

      {/* Borders */}
      <button
        type="button"
        onClick={(e) => toggleAnchoredMenu('border', e, 176)}
        className={`${btnBase} ${openMenu === 'border' ? 'bg-slate-200' : ''}`}
        title="Borders"
        aria-label="Borders"
      >
        <Grid className="h-3.5 w-3.5" />
      </button>

      <span className={divider} />

      {/* Alignment */}
      <button
        type="button"
        onClick={(e) => toggleAnchoredMenu('align', e, 160)}
        className={`inline-flex h-9 sm:h-7 min-w-[40px] sm:min-w-[34px] shrink-0 items-center justify-center gap-0.5 rounded-md px-1 text-slate-700 hover:bg-slate-100 active:bg-slate-200 transition-colors cursor-pointer ${
          openMenu === 'align' ? 'bg-slate-200' : activeStyle.align ? btnActive : ''
        }`}
        title={
          activeStyle.align === 'center'
            ? 'Alignment: Center'
            : activeStyle.align === 'right'
              ? 'Alignment: Right'
              : activeStyle.align === 'left'
                ? 'Alignment: Left'
                : 'Alignment'
        }
        aria-label="Alignment"
        aria-haspopup="menu"
        aria-expanded={openMenu === 'align'}
      >
        {activeStyle.align === 'center' ? (
          <AlignCenter className="h-3.5 w-3.5" />
        ) : activeStyle.align === 'right' ? (
          <AlignRight className="h-3.5 w-3.5" />
        ) : (
          <AlignLeft className="h-3.5 w-3.5" />
        )}
        <ChevronDown className="h-2.5 w-2.5 opacity-60" />
      </button>
      <button
        type="button"
        onClick={() => onToggleStyle('wrap')}
        className={`${btnBase} ${activeStyle.wrap ? btnActive : ''}`}
        title="Wrap text"
        aria-label="Wrap text"
      >
        <WrapText className="h-3.5 w-3.5" />
      </button>
      <button
        type="button"
        onClick={onToggleMerge}
        disabled={!canMergeCells && !isMergedSelection}
        className={`${btnBase} ${isMergedSelection ? btnActive : ''}`}
        title={
          isMergedSelection
            ? 'Unmerge cells'
            : canMergeCells
              ? 'Merge selected cells'
              : 'Select multiple cells to merge'
        }
        aria-label={isMergedSelection ? 'Unmerge cells' : 'Merge cells'}
        aria-pressed={isMergedSelection}
      >
        {isMergedSelection ? (
          <TableCellsSplit className="h-3.5 w-3.5" />
        ) : (
          <TableCellsMerge className="h-3.5 w-3.5" />
        )}
      </button>
      {onOpenLink && (
        <button
          type="button"
          onClick={onOpenLink}
          className={`${btnBase} ${hasActiveLink ? btnActive : ''}`}
          title={hasActiveLink ? 'Edit cell link (Ctrl/⌘+K)' : 'Insert link (Ctrl/⌘+K)'}
          aria-label={hasActiveLink ? 'Edit link' : 'Insert link'}
          aria-pressed={hasActiveLink}
        >
          <Link2 className="h-3.5 w-3.5" />
        </button>
      )}
      <button
        type="button"
        onClick={onClearFormat}
        className={btnBase}
        title="Clear formatting"
        aria-label="Clear formatting"
      >
        <Eraser className="h-3.5 w-3.5" />
      </button>

      <span className={divider} />

      {/* Rows / Columns / Sort / Freeze */}
      <button
        type="button"
        onClick={(e) => toggleAnchoredMenu('rows', e, 192)}
        className={`inline-flex h-9 sm:h-7 shrink-0 items-center gap-1 rounded-md px-2.5 sm:px-2 text-xs font-medium text-slate-700 hover:bg-slate-200/80 active:bg-slate-200 cursor-pointer ${
          openMenu === 'rows' ? 'bg-slate-200' : ''
        }`}
        title="Insert or delete rows and columns"
      >
        <Rows3 className="h-3.5 w-3.5" />
        <span className="hidden sm:inline">Rows/Cols</span>
      </button>
      <button
        type="button"
        onClick={(e) => toggleAnchoredMenu('freeze', e, 272)}
        className={`inline-flex h-9 sm:h-7 min-w-[40px] sm:min-w-[34px] shrink-0 items-center justify-center gap-0.5 rounded-md px-1 text-slate-700 transition-colors cursor-pointer ${
          openMenu === 'freeze'
            ? 'bg-slate-200'
            : hasFreeze
              ? btnActive
              : 'hover:bg-slate-200/80 active:bg-slate-200'
        }`}
        title={freezeTitle}
        aria-label="Freeze rows and columns"
        aria-haspopup="menu"
        aria-expanded={openMenu === 'freeze'}
      >
        <Pin className="h-3.5 w-3.5" />
        <ChevronDown className="h-2.5 w-2.5 opacity-60" />
      </button>
      {hasViewMenu && (
        <button
          type="button"
          onClick={(e) => toggleAnchoredMenu('view', e, 264)}
          className={`inline-flex h-9 sm:h-7 shrink-0 items-center gap-1 rounded-md px-2.5 sm:px-2 text-xs font-medium transition-colors cursor-pointer ${
            openMenu === 'view'
              ? 'bg-slate-200 text-slate-800'
              : hasCustomView
                ? btnActive
                : 'text-slate-700 hover:bg-slate-200/80 active:bg-slate-200'
          }`}
          title={
            zoom !== 100
              ? `View options (${zoom}% zoom)`
              : 'View options (gridlines, headers, zoom, sidebar)'
          }
          aria-label="View options"
          aria-haspopup="menu"
          aria-expanded={openMenu === 'view'}
        >
          <Eye className="h-3.5 w-3.5" />
          <span className="hidden sm:inline">View</span>
          {zoom !== 100 && (
            <span className="hidden sm:inline font-mono text-[10px] tabular-nums opacity-80">
              {zoom}%
            </span>
          )}
          <ChevronDown className="h-2.5 w-2.5 opacity-60" />
        </button>
      )}
      <button
        type="button"
        onClick={onOpenFind}
        className={btnBase}
        title="Find and replace (Ctrl+F)"
        aria-label="Find and replace"
      >
        <Search className="h-3.5 w-3.5" />
      </button>
      </div>

      {/* Row 2: Data & Objects (Filter & Sort, Tables, Dropdowns, Charts, Pivot Tables, Named Ranges, Docs) */}
      <div className="flex items-center gap-1.5 overflow-x-auto no-scrollbar border-t border-slate-200/80 px-2 py-1">
        <button
          type="button"
          onClick={(e) => toggleAnchoredMenu('filter-sort', e, 224)}
          className={`inline-flex h-9 sm:h-7 shrink-0 items-center gap-1.5 rounded-md border px-2.5 text-xs font-medium whitespace-nowrap transition-colors cursor-pointer ${
            openMenu === 'filter-sort'
              ? 'border-slate-300 bg-slate-200 text-slate-800'
              : filterActive
                ? 'border-[#0D6E52] bg-[#D1FAE5] text-[#065F46] hover:bg-[#A7F3D0]'
                : 'border-slate-200 bg-white text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] active:bg-slate-50'
          }`}
          title={
            filterActive && filterRangeLabel
              ? `Filter & Sort — Filtering ${filterRangeLabel}${filterCount > 0 ? ` (${filterCount} active)` : ''}`
              : filterActive
                ? 'Filter & Sort — Filter active'
                : 'Filter and sort data'
          }
          aria-label="Filter and sort"
          aria-haspopup="menu"
          aria-expanded={openMenu === 'filter-sort'}
        >
          <Filter className="h-3.5 w-3.5" />
          <span className={`hidden sm:inline ${filterActive && filterRangeLabel ? 'font-mono tabular-nums' : ''}`}>
            {filterActive && filterRangeLabel
              ? filterCount > 0
                ? `${filterRangeLabel} (${filterCount})`
                : filterRangeLabel
              : filterCount > 0
                ? `Filter & Sort (${filterCount})`
                : 'Filter & Sort'}
          </span>
          <ChevronDown className="h-2.5 w-2.5 opacity-60" />
        </button>
        <button
          type="button"
          onClick={onOpenTables}
          className={`inline-flex h-9 sm:h-7 shrink-0 items-center gap-1.5 rounded-md border px-2.5 text-xs font-medium whitespace-nowrap transition-colors cursor-pointer ${
            activeTableName
              ? 'border-[#0D6E52] bg-[#D1FAE5] text-[#065F46] hover:bg-[#A7F3D0]'
              : tableCount && tableCount > 0
                ? 'border-[#0D6E52]/35 bg-[#ECFDF5] text-[#065F46] hover:bg-[#D1FAE5]'
                : 'border-slate-200 bg-white text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] active:bg-slate-50'
          }`}
          title={
            activeTableName
              ? `Tables & data entry — ${activeTableName}`
              : tableCount && tableCount > 0
                ? `Create, manage, or enter data into tables (${tableCount})`
                : 'Create a table, enter data via form, or convert selection'
          }
          aria-label="Tables"
          aria-pressed={Boolean(activeTableName)}
        >
          <Table2 className="h-3.5 w-3.5" />
          <span className="hidden sm:inline">
            {activeTableName
              ? activeTableName
              : tableCount && tableCount > 0
                ? `Table (${tableCount})`
                : 'Table'}
          </span>
        </button>
        {onToggleDropdownManager && (
          <button
            type="button"
            data-dropdown-manager-btn="true"
            onClick={(e) => onToggleDropdownManager(e.currentTarget.getBoundingClientRect())}
            className={`inline-flex h-9 sm:h-7 shrink-0 items-center gap-1.5 rounded-md border px-2.5 text-xs font-medium whitespace-nowrap transition-colors cursor-pointer ${
              dropdownManagerOpen
                ? 'border-[#0D6E52] bg-[#D1FAE5] text-[#065F46] hover:bg-[#A7F3D0]'
                : dropdownCount > 0
                  ? 'border-[#0D6E52]/35 bg-[#ECFDF5] text-[#065F46] hover:bg-[#D1FAE5]'
                  : 'border-slate-200 bg-white text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] active:bg-slate-50'
            }`}
            title="Open Dropdowns menu"
            aria-label="Dropdowns"
            aria-expanded={dropdownManagerOpen}
            aria-haspopup="dialog"
          >
            <ChevronDownSquare className="h-3.5 w-3.5" />
            <span className="hidden sm:inline">
              {dropdownCount > 0 ? `Dropdowns (${dropdownCount})` : 'Dropdowns'}
            </span>
          </button>
        )}
        <button
          type="button"
          onClick={onOpenCharts}
          className={`inline-flex h-9 sm:h-7 shrink-0 items-center gap-1.5 rounded-md border px-2.5 text-xs font-medium whitespace-nowrap transition-colors cursor-pointer ${
            chartCount > 0
              ? 'border-[#0D6E52]/35 bg-[#ECFDF5] text-[#065F46] hover:bg-[#D1FAE5]'
              : 'border-slate-200 bg-white text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] active:bg-slate-50'
          }`}
          title="Create and edit charts from sheet data"
          aria-label="Charts"
        >
          <BarChart3 className="h-3.5 w-3.5" />
          <span className="hidden sm:inline">
            {chartCount > 0 ? `Charts (${chartCount})` : 'Charts'}
          </span>
        </button>
        <button
          type="button"
          onClick={onOpenPivot}
          className={`inline-flex h-9 sm:h-7 shrink-0 items-center gap-1.5 rounded-md border px-2.5 text-xs font-medium whitespace-nowrap transition-colors cursor-pointer ${
            activePivotName
              ? 'border-[#0D6E52] bg-[#D1FAE5] text-[#065F46] hover:bg-[#A7F3D0]'
              : pivotCount > 0
                ? 'border-[#0D6E52]/35 bg-[#ECFDF5] text-[#065F46] hover:bg-[#D1FAE5]'
                : 'border-slate-200 bg-white text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] active:bg-slate-50'
          }`}
          title={
            activePivotName
              ? `Open settings for pivot table "${activePivotName}"`
              : 'Create a live pivot table from a structured table or cell range'
          }
          aria-label="Pivot table"
          aria-pressed={Boolean(activePivotName)}
        >
          <TableProperties className="h-3.5 w-3.5" />
          <span className="hidden sm:inline max-w-[140px] truncate">
            {activePivotName
              ? activePivotName
              : pivotCount > 0
                ? `Pivot (${pivotCount})`
                : 'Pivot'}
          </span>
        </button>
        {onAddTextBox && (
          <button
            type="button"
            onClick={onAddTextBox}
            className={`inline-flex h-9 sm:h-7 shrink-0 items-center gap-1.5 rounded-md border px-2.5 text-xs font-medium whitespace-nowrap transition-colors cursor-pointer ${
              textBoxCount > 0
                ? 'border-[#0D6E52]/35 bg-[#ECFDF5] text-[#065F46] hover:bg-[#D1FAE5]'
                : 'border-slate-200 bg-white text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] active:bg-slate-50'
            }`}
            title="Insert a floating rich-text box onto this sheet"
            aria-label="Insert text box"
          >
            <StickyNote className="h-3.5 w-3.5" />
            <span className="hidden sm:inline">
              {textBoxCount > 0 ? `Text Box (${textBoxCount})` : 'Text Box'}
            </span>
          </button>
        )}
        {onOpenNameManager && (() => {
          const totalNames = namedRangeCount + namedFunctionCount;
          return (
            <button
              type="button"
              onClick={onOpenNameManager}
              className={`inline-flex h-9 sm:h-7 shrink-0 items-center gap-1.5 rounded-md border px-2.5 text-xs font-medium whitespace-nowrap transition-colors cursor-pointer ${
                totalNames > 0
                  ? 'border-[#0D6E52]/35 bg-[#ECFDF5] text-[#065F46] hover:bg-[#D1FAE5]'
                  : 'border-slate-200 bg-white text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] active:bg-slate-50'
              }`}
              title="Open Name Manager to manage named ranges and named functions"
              aria-label="Name Manager"
            >
              <Tag className="h-3.5 w-3.5" />
              <span className="hidden sm:inline">
                {totalNames > 0 ? `Names (${totalNames})` : 'Names'}
              </span>
            </button>
          );
        })()}
        {onOpenConditionalFormatting && (
          <button
            type="button"
            onClick={onOpenConditionalFormatting}
            className={`inline-flex h-9 sm:h-7 shrink-0 items-center gap-1.5 rounded-md border px-2.5 text-xs font-medium whitespace-nowrap transition-colors cursor-pointer ${
              conditionalFormatCount > 0
                ? 'border-[#0D6E52]/35 bg-[#ECFDF5] text-[#065F46] hover:bg-[#D1FAE5]'
                : 'border-slate-200 bg-white text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] active:bg-slate-50'
            }`}
            title="Manage conditional formatting rules (color scales, data bars, duplicates, value rules)"
            aria-label="Conditional formatting"
          >
            <Palette className="h-3.5 w-3.5" />
            <span className="hidden sm:inline">
              {conditionalFormatCount > 0
                ? `Conditional (${conditionalFormatCount})`
                : 'Conditional'}
            </span>
          </button>
        )}
        {onOpenProtections && (
          <button
            type="button"
            onClick={onOpenProtections}
            className={`inline-flex h-9 sm:h-7 shrink-0 items-center gap-1.5 rounded-md border px-2.5 text-xs font-medium whitespace-nowrap transition-colors cursor-pointer ${
              protectionCount > 0
                ? 'border-amber-400/70 bg-amber-50 text-amber-900 hover:bg-amber-100'
                : 'border-slate-200 bg-white text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] active:bg-slate-50'
            }`}
            title={
              protectionCount > 0
                ? `Manage protections (${protectionCount} active)`
                : 'Protect workbook, sheets, or cell ranges'
            }
            aria-label="Protect sheets, ranges, and workbook"
          >
            <Shield className="h-3.5 w-3.5" />
            <span className="hidden sm:inline">
              {protectionCount > 0 ? `Protect (${protectionCount})` : 'Protect'}
            </span>
          </button>
        )}
        {onOpenSqlFileModal && (
          <button
            type="button"
            onClick={onOpenSqlFileModal}
            className="inline-flex h-9 sm:h-7 shrink-0 items-center gap-1.5 rounded-md border border-slate-200 bg-white px-2.5 text-xs font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] active:bg-slate-50 whitespace-nowrap transition-colors cursor-pointer"
            title="Run or link a .sql query file into this workbook"
            aria-label="Run .sql file"
          >
            <FileCode2 className="h-3.5 w-3.5" />
            <span className="hidden sm:inline">SQL</span>
          </button>
        )}

        <div className="flex-1 min-w-2" />

        {onToggleCommentsPanel && (
          <button
            type="button"
            onClick={onToggleCommentsPanel}
            className={`inline-flex h-9 sm:h-7 shrink-0 items-center gap-1.5 rounded-md border px-2.5 text-xs font-medium whitespace-nowrap transition-colors cursor-pointer ${
              commentsPanelOpen
                ? 'border-[#0D6E52] bg-[#D1FAE5] text-[#065F46] hover:bg-[#A7F3D0]'
                : commentCount > 0
                  ? 'border-[#0D6E52]/35 bg-[#ECFDF5] text-[#065F46] hover:bg-[#D1FAE5]'
                  : 'border-slate-200 bg-white text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] active:bg-slate-50'
            }`}
            title="Show or hide cell comments (Ctrl/⌘+Shift+M to comment)"
            aria-label="Comments"
            aria-pressed={commentsPanelOpen}
          >
            <MessageSquare className="h-3.5 w-3.5" />
            <span className="hidden sm:inline tabular-nums">
              {commentCount > 0 ? `Comments (${commentCount})` : 'Comments'}
            </span>
          </button>
        )}

        <button
          type="button"
          onClick={onOpenFunctionDocs}
          className="inline-flex h-9 sm:h-7 shrink-0 items-center gap-1.5 rounded-md border border-slate-200 bg-white px-2.5 text-xs font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] active:bg-slate-50 whitespace-nowrap cursor-pointer"
          title="Documentation: features, functions & shortcuts"
          aria-label="Documentation"
        >
          <BookOpen className="h-3.5 w-3.5" />
          <span className="hidden sm:inline">Docs</span>
        </button>
      </div>

      {/* Popover Menus anchored dynamically under their toolbar buttons */}
      {openMenu === 'text' && (
        <ColorPickerPopover
          title="Text color"
          resetLabel="Default"
          resetSwatchBg="#0F172A"
          selectedColor={activeStyle.color}
          recentColors={recentColors}
          position={menuPos}
          onAddRecent={handleAddRecentColor}
          onSelect={(color) => {
            onSetColor(color);
            setOpenMenu(null);
          }}
        />
      )}

      {openMenu === 'fill' && (
        <ColorPickerPopover
          title="Cell fill"
          resetLabel="No fill"
          resetSwatchBg="#FFFFFF"
          selectedColor={activeStyle.bg}
          recentColors={recentColors}
          position={menuPos}
          onAddRecent={handleAddRecentColor}
          onSelect={(bg) => {
            onSetBg(bg);
            setOpenMenu(null);
          }}
        />
      )}

      {openMenu === 'border' && (
        <div
          className="fixed z-40 w-44 rounded-lg border border-slate-200 bg-white py-1 shadow-lg text-sm sm:text-xs text-slate-700"
          style={{ top: menuPos.top, left: menuPos.left }}
        >
          {(
            [
              ['all', 'All borders'],
              ['outer', 'Outer border'],
              ['bottom', 'Bottom border'],
              ['thick-bottom', 'Strong bottom border'],
              ['top-bottom', 'Top & bottom'],
              ['none', 'No borders'],
            ] as [BorderPreset, string][]
          ).map(([preset, label]) => (
            <button
              key={preset}
              type="button"
              onClick={() => {
                onSetBorders(preset);
                setOpenMenu(null);
              }}
              className="flex w-full items-center px-3 py-2.5 sm:py-1.5 hover:bg-slate-100 active:bg-slate-100 cursor-pointer"
            >
              {label}
            </button>
          ))}
        </div>
      )}

      {openMenu === 'align' && (
        <div
          role="menu"
          aria-label="Horizontal alignment"
          className="fixed z-40 w-40 rounded-lg border border-slate-200 bg-white py-1 shadow-lg text-sm sm:text-xs text-slate-700"
          style={{ top: menuPos.top, left: menuPos.left }}
        >
          {(
            [
              { value: 'left', label: 'Align left', icon: AlignLeft },
              { value: 'center', label: 'Align center', icon: AlignCenter },
              { value: 'right', label: 'Align right', icon: AlignRight },
            ] as const
          ).map(({ value, label, icon: Icon }) => {
            const active = activeStyle.align === value;
            return (
              <button
                key={value}
                type="button"
                role="menuitem"
                onClick={() => {
                  onSetAlign(value);
                  setOpenMenu(null);
                }}
                className={`flex w-full items-center gap-2 px-3 py-2.5 sm:py-1.5 cursor-pointer ${
                  active
                    ? 'bg-[#ECFDF5] font-medium text-[#065F46]'
                    : 'hover:bg-slate-100 active:bg-slate-100'
                }`}
              >
                <Icon className="h-3.5 w-3.5 shrink-0" />
                <span className="flex-1 text-left">{label}</span>
                {active && <Check className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />}
              </button>
            );
          })}
        </div>
      )}

      {openMenu === 'freeze' && (
        <div
          role="menu"
          aria-label="Freeze rows and columns"
          className="fixed z-40 w-[272px] max-w-[calc(100vw-24px)] rounded-xl border border-slate-200 bg-white p-2.5 shadow-xl text-sm sm:text-xs text-slate-700"
          style={{ top: menuPos.top, left: menuPos.left }}
          onMouseDown={(e) => e.stopPropagation()}
          onTouchStart={(e) => e.stopPropagation()}
        >
          {/* Header */}
          <div className="mb-2 flex items-center justify-between gap-2 px-0.5">
            <span className="text-[11px] font-semibold text-slate-600">Freeze panes</span>
            <span className="font-mono text-[11px] tabular-nums text-slate-500">
              {freezeSummaryShort}
            </span>
          </div>

          {/* Freeze up to active cell (both rows and columns) */}
          <button
            type="button"
            role="menuitem"
            onClick={() => {
              onSetFreeze(targetRowFreeze, targetColFreeze);
              setOpenMenu(null);
            }}
            className={`mb-2.5 flex w-full items-center gap-2 rounded-lg border px-2.5 py-2 sm:py-1.5 text-left transition-colors cursor-pointer ${
              clampedFrozenRows === targetRowFreeze && clampedFrozenCols === targetColFreeze
                ? 'border-[#0D6E52]/40 bg-[#ECFDF5] font-medium text-[#065F46]'
                : 'border-slate-200 bg-slate-50/70 hover:border-[#0D6E52]/40 hover:bg-[#ECFDF5]/60'
            }`}
          >
            <Pin className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />
            <span className="min-w-0 flex-1 truncate">
              Up to Row {targetRowFreeze} &amp; Col {colIndexToLetter(Math.max(0, targetColFreeze - 1))}
            </span>
            {clampedFrozenRows === targetRowFreeze && clampedFrozenCols === targetColFreeze && (
              <Check className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />
            )}
          </button>

          {/* Rows section */}
          <div className="border-t border-slate-100 pt-2">
            <div className="mb-1.5 flex items-center justify-between gap-2 px-0.5">
              <span className="inline-flex items-center gap-1.5 text-[11px] font-semibold text-slate-600">
                <Rows3 className="h-3.5 w-3.5 text-slate-400" />
                Freeze rows
              </span>
              <div className="flex items-center gap-1">
                <button
                  type="button"
                  disabled={clampedFrozenRows <= 0}
                  onClick={() => onSetFreeze(Math.max(0, clampedFrozenRows - 1), clampedFrozenCols)}
                  aria-label="Freeze one fewer row"
                  className="inline-flex h-6 w-6 items-center justify-center rounded border border-slate-200 bg-white text-slate-600 hover:bg-slate-100 disabled:opacity-35 cursor-pointer"
                >
                  −
                </button>
                <input
                  type="number"
                  min={0}
                  max={maxFreezeRows}
                  value={clampedFrozenRows}
                  onChange={(e) => {
                    const parsed = parseInt(e.target.value, 10);
                    const next = Number.isFinite(parsed)
                      ? Math.max(0, Math.min(parsed, maxFreezeRows))
                      : 0;
                    onSetFreeze(next, clampedFrozenCols);
                  }}
                  aria-label="Freeze up to row number"
                  className="h-6 w-12 rounded border border-slate-200 bg-slate-50 px-1 text-center font-mono text-xs tabular-nums text-slate-800 focus:border-[#0D6E52] focus:bg-white focus:outline-none"
                />
                <button
                  type="button"
                  disabled={clampedFrozenRows >= maxFreezeRows}
                  onClick={() =>
                    onSetFreeze(Math.min(maxFreezeRows, clampedFrozenRows + 1), clampedFrozenCols)
                  }
                  aria-label="Freeze one more row"
                  className="inline-flex h-6 w-6 items-center justify-center rounded border border-slate-200 bg-white text-slate-600 hover:bg-slate-100 disabled:opacity-35 cursor-pointer"
                >
                  +
                </button>
              </div>
            </div>
            <div className="grid grid-cols-4 gap-1">
              {[
                { label: 'None', value: 0 },
                { label: 'Row 1', value: Math.min(1, maxFreezeRows) },
                { label: 'Rows 1–2', value: Math.min(2, maxFreezeRows) },
                { label: `Row ${targetRowFreeze}`, value: targetRowFreeze },
              ].map((opt, idx) => {
                const isActive = clampedFrozenRows === opt.value;
                const isDup =
                  idx === 3 && (targetRowFreeze === 0 || targetRowFreeze === 1 || targetRowFreeze === 2);
                return (
                  <button
                    key={`${idx}-${opt.value}`}
                    type="button"
                    disabled={isDup}
                    onClick={() => onSetFreeze(opt.value, clampedFrozenCols)}
                    className={`rounded-md border px-1 py-1 text-[11px] font-medium transition-colors cursor-pointer disabled:cursor-default disabled:opacity-40 ${
                      isActive && !isDup
                        ? 'border-[#0D6E52] bg-[#D1FAE5] text-[#065F46]'
                        : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-50'
                    }`}
                  >
                    {opt.label}
                  </button>
                );
              })}
            </div>
          </div>

          {/* Columns section */}
          <div className="mt-2.5 border-t border-slate-100 pt-2">
            <div className="mb-1.5 flex items-center justify-between gap-2 px-0.5">
              <span className="inline-flex items-center gap-1.5 text-[11px] font-semibold text-slate-600">
                <Columns3 className="h-3.5 w-3.5 text-slate-400" />
                Freeze cols
              </span>
              <div className="flex items-center gap-1">
                <button
                  type="button"
                  disabled={clampedFrozenCols <= 0}
                  onClick={() => onSetFreeze(clampedFrozenRows, Math.max(0, clampedFrozenCols - 1))}
                  aria-label="Freeze one fewer column"
                  className="inline-flex h-6 w-6 items-center justify-center rounded border border-slate-200 bg-white text-slate-600 hover:bg-slate-100 disabled:opacity-35 cursor-pointer"
                >
                  −
                </button>
                <select
                  value={clampedFrozenCols}
                  onChange={(e) => onSetFreeze(clampedFrozenRows, Number(e.target.value))}
                  aria-label="Freeze up to column"
                  className="h-6 min-w-[54px] rounded border border-slate-200 bg-slate-50 px-1 text-center font-mono text-xs text-slate-800 focus:border-[#0D6E52] focus:bg-white focus:outline-none cursor-pointer"
                >
                  <option value={0}>None</option>
                  {Array.from({ length: maxFreezeCols }, (_, i) => (
                    <option key={i + 1} value={i + 1}>
                      {colIndexToLetter(i)}
                    </option>
                  ))}
                </select>
                <button
                  type="button"
                  disabled={clampedFrozenCols >= maxFreezeCols}
                  onClick={() =>
                    onSetFreeze(clampedFrozenRows, Math.min(maxFreezeCols, clampedFrozenCols + 1))
                  }
                  aria-label="Freeze one more column"
                  className="inline-flex h-6 w-6 items-center justify-center rounded border border-slate-200 bg-white text-slate-600 hover:bg-slate-100 disabled:opacity-35 cursor-pointer"
                >
                  +
                </button>
              </div>
            </div>
            <div className="grid grid-cols-4 gap-1">
              {[
                { label: 'None', value: 0 },
                { label: 'Col A', value: Math.min(1, maxFreezeCols) },
                { label: 'A–B', value: Math.min(2, maxFreezeCols) },
                { label: `Col ${activeColLetter}`, value: targetColFreeze },
              ].map((opt, idx) => {
                const isActive = clampedFrozenCols === opt.value;
                const isDup =
                  idx === 3 && (targetColFreeze === 0 || targetColFreeze === 1 || targetColFreeze === 2);
                return (
                  <button
                    key={`${idx}-${opt.value}`}
                    type="button"
                    disabled={isDup}
                    onClick={() => onSetFreeze(clampedFrozenRows, opt.value)}
                    className={`rounded-md border px-1 py-1 text-[11px] font-medium transition-colors cursor-pointer disabled:cursor-default disabled:opacity-40 ${
                      isActive && !isDup
                        ? 'border-[#0D6E52] bg-[#D1FAE5] text-[#065F46]'
                        : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-50'
                    }`}
                  >
                    {opt.label}
                  </button>
                );
              })}
            </div>
          </div>

          {/* Footer: Unfreeze all */}
          <div className="mt-2.5 border-t border-slate-100 pt-2">
            <button
              type="button"
              disabled={!hasFreeze}
              onClick={() => {
                onSetFreeze(0, 0);
                setOpenMenu(null);
              }}
              className="w-full rounded-md border border-slate-200 px-2.5 py-1.5 text-[11px] font-medium text-slate-600 hover:bg-slate-100 hover:text-slate-900 disabled:opacity-40 disabled:pointer-events-none cursor-pointer"
            >
              Unfreeze all
            </button>
          </div>
        </div>
      )}

      {openMenu === 'view' && (
        <div
          role="menu"
          aria-label="View options"
          className="fixed z-40 w-[264px] max-w-[calc(100vw-24px)] rounded-xl border border-slate-200 bg-white p-2.5 shadow-xl text-sm sm:text-xs text-slate-700"
          style={{ top: menuPos.top, left: menuPos.left }}
          onMouseDown={(e) => e.stopPropagation()}
          onTouchStart={(e) => e.stopPropagation()}
        >
          {/* Header */}
          <div className="mb-2 flex items-center justify-between gap-2 px-0.5">
            <span className="text-[11px] font-semibold text-slate-600">View options</span>
            {onResetView && (
              <button
                type="button"
                disabled={!hasCustomView}
                onClick={() => onResetView()}
                className="rounded-md border border-slate-200 px-2 py-0.5 text-[11px] font-medium text-slate-600 hover:border-slate-300 hover:bg-slate-100 hover:text-slate-900 disabled:opacity-40 disabled:pointer-events-none cursor-pointer"
              >
                Reset
              </button>
            )}
          </div>

          {/* Zoom Controls */}
          {onSetZoom && (
            <div className="mb-2.5 border-t border-slate-100 pt-2">
              <div className="mb-1.5 flex items-center justify-between gap-2 px-0.5">
                <span className="text-[11px] font-semibold text-slate-600">Zoom</span>
                <div className="flex items-center gap-1">
                  <button
                    type="button"
                    disabled={zoom <= 50}
                    onClick={() => onSetZoom(Math.max(50, zoom - 10))}
                    aria-label="Zoom out"
                    title="Zoom out"
                    className="inline-flex h-6 w-6 items-center justify-center rounded border border-slate-200 bg-white text-slate-600 hover:bg-slate-100 disabled:opacity-35 cursor-pointer"
                  >
                    <Minus className="h-3 w-3" />
                  </button>
                  <button
                    type="button"
                    onClick={() => onSetZoom(100)}
                    title="Reset zoom to 100%"
                    aria-label={`Current zoom ${zoom} percent. Click to reset to 100%`}
                    className="h-6 min-w-[48px] rounded border border-slate-200 bg-slate-50 px-1.5 font-mono text-[11px] font-medium tabular-nums text-slate-800 hover:border-[#0D6E52]/50 hover:bg-white cursor-pointer"
                  >
                    {zoom}%
                  </button>
                  <button
                    type="button"
                    disabled={zoom >= 200}
                    onClick={() => onSetZoom(Math.min(200, zoom + 10))}
                    aria-label="Zoom in"
                    title="Zoom in"
                    className="inline-flex h-6 w-6 items-center justify-center rounded border border-slate-200 bg-white text-slate-600 hover:bg-slate-100 disabled:opacity-35 cursor-pointer"
                  >
                    <Plus className="h-3 w-3" />
                  </button>
                </div>
              </div>
              <div className="grid grid-cols-4 gap-1">
                {[75, 100, 125, 150].map((preset) => {
                  const active = zoom === preset;
                  return (
                    <button
                      key={preset}
                      type="button"
                      onClick={() => onSetZoom(preset)}
                      className={`rounded-md border px-1 py-1 font-mono text-[11px] font-medium tabular-nums transition-colors cursor-pointer ${
                        active
                          ? 'border-[#0D6E52] bg-[#D1FAE5] text-[#065F46]'
                          : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-50'
                      }`}
                    >
                      {preset}%
                    </button>
                  );
                })}
              </div>
            </div>
          )}

          {/* Show / Hide Toggles */}
          <div className="border-t border-slate-100 pt-1.5 space-y-0.5">
            {onToggleGridlines && (
              <button
                type="button"
                role="menuitemcheckbox"
                aria-checked={showGridlines}
                onClick={onToggleGridlines}
                className={`flex w-full items-center gap-2 rounded-md px-2 py-2 sm:py-1.5 transition-colors cursor-pointer ${
                  showGridlines
                    ? 'text-slate-800 hover:bg-slate-100'
                    : 'text-slate-500 hover:bg-slate-100'
                }`}
              >
                <Grid3X3 className="h-3.5 w-3.5 shrink-0 text-slate-400" />
                <span className="flex-1 text-left">Gridlines</span>
                {showGridlines && <Check className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />}
              </button>
            )}
            {onToggleHeaders && (
              <button
                type="button"
                role="menuitemcheckbox"
                aria-checked={showHeaders}
                onClick={onToggleHeaders}
                className={`flex w-full items-center gap-2 rounded-md px-2 py-2 sm:py-1.5 transition-colors cursor-pointer ${
                  showHeaders
                    ? 'text-slate-800 hover:bg-slate-100'
                    : 'text-slate-500 hover:bg-slate-100'
                }`}
              >
                <Columns3 className="h-3.5 w-3.5 shrink-0 text-slate-400" />
                <span className="flex-1 text-left">Row &amp; column headers</span>
                {showHeaders && <Check className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />}
              </button>
            )}
            {onToggleFormulaBar && (
              <button
                type="button"
                role="menuitemcheckbox"
                aria-checked={showFormulaBar}
                onClick={onToggleFormulaBar}
                className={`flex w-full items-center gap-2 rounded-md px-2 py-2 sm:py-1.5 transition-colors cursor-pointer ${
                  showFormulaBar
                    ? 'text-slate-800 hover:bg-slate-100'
                    : 'text-slate-500 hover:bg-slate-100'
                }`}
              >
                <FunctionSquare className="h-3.5 w-3.5 shrink-0 text-slate-400" />
                <span className="flex-1 text-left">Formula bar</span>
                {showFormulaBar && <Check className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />}
              </button>
            )}
            {onToggleSidebar && (
              <button
                type="button"
                role="menuitemcheckbox"
                aria-checked={sidebarOpen}
                onClick={onToggleSidebar}
                className={`flex w-full items-center gap-2 rounded-md px-2 py-2 sm:py-1.5 transition-colors cursor-pointer ${
                  sidebarOpen
                    ? 'text-slate-800 hover:bg-slate-100'
                    : 'text-slate-500 hover:bg-slate-100'
                }`}
              >
                <PanelLeft className="h-3.5 w-3.5 shrink-0 text-slate-400" />
                <span className="flex-1 text-left">Files sidebar</span>
                {sidebarOpen && <Check className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />}
              </button>
            )}
          </div>
        </div>
      )}

      {openMenu === 'filter-sort' && (
        <div
          role="menu"
          aria-label="Filter and sort"
          className="fixed z-40 w-56 rounded-lg border border-slate-200 bg-white py-1 shadow-lg text-sm sm:text-xs text-slate-700"
          style={{ top: menuPos.top, left: menuPos.left }}
          onMouseDown={(e) => e.stopPropagation()}
          onTouchStart={(e) => e.stopPropagation()}
        >
          <button
            type="button"
            role="menuitem"
            onClick={() => {
              onToggleFilter();
              setOpenMenu(null);
            }}
            className={`flex w-full items-center gap-2 px-3 py-2.5 sm:py-1.5 cursor-pointer ${
              filterActive
                ? 'bg-[#ECFDF5] font-medium text-[#065F46] hover:bg-[#D1FAE5]'
                : 'hover:bg-slate-100 active:bg-slate-100'
            }`}
          >
            <Filter className="h-3.5 w-3.5 shrink-0" />
            <span className="flex-1 text-left">
              {filterActive ? 'Turn off filter' : 'Filter selected range'}
            </span>
            {filterActive && (
              <span className="font-mono text-[10px] tabular-nums text-[#047857]">
                {filterRangeLabel ?? 'On'}
              </span>
            )}
          </button>
          <div className="my-1 border-t border-slate-100" />
          <div className="px-3 py-1 text-[10px] font-semibold uppercase tracking-wide text-slate-400">
            Sort column {activeColLetter}
          </div>
          <button
            type="button"
            role="menuitem"
            onClick={() => {
              onSortCol(true);
              setOpenMenu(null);
            }}
            className="flex w-full items-center gap-2 px-3 py-2.5 sm:py-1.5 hover:bg-slate-100 active:bg-slate-100 cursor-pointer"
          >
            <ArrowUpAZ className="h-3.5 w-3.5 shrink-0 text-slate-500" />
            <span className="flex-1 text-left">Sort A to Z</span>
          </button>
          <button
            type="button"
            role="menuitem"
            onClick={() => {
              onSortCol(false);
              setOpenMenu(null);
            }}
            className="flex w-full items-center gap-2 px-3 py-2.5 sm:py-1.5 hover:bg-slate-100 active:bg-slate-100 cursor-pointer"
          >
            <ArrowDownZA className="h-3.5 w-3.5 shrink-0 text-slate-500" />
            <span className="flex-1 text-left">Sort Z to A</span>
          </button>
        </div>
      )}

      {openMenu === 'rows' && (
        <div
          className="fixed z-40 w-48 rounded-lg border border-slate-200 bg-white py-1 shadow-lg text-sm sm:text-xs text-slate-700"
          style={{ top: menuPos.top, left: menuPos.left }}
        >
          <button
            type="button"
            onClick={() => {
              onInsertRow();
              setOpenMenu(null);
            }}
            className="flex w-full items-center gap-2 px-3 py-2.5 sm:py-1.5 hover:bg-slate-100 cursor-pointer"
          >
            <Rows3 className="h-3.5 w-3.5 text-slate-500" />
            {selectedRowCount > 1 ? `Insert ${selectedRowCount} rows above` : 'Insert row above'}
          </button>
          <button
            type="button"
            onClick={() => {
              onDeleteRow();
              setOpenMenu(null);
            }}
            className="flex w-full items-center gap-2 px-3 py-2.5 sm:py-1.5 text-red-600 hover:bg-red-50 cursor-pointer"
          >
            <Trash2 className="h-3.5 w-3.5" />
            Delete active row
          </button>
          <div className="my-1 border-t border-slate-100" />
          <button
            type="button"
            onClick={() => {
              onInsertCol();
              setOpenMenu(null);
            }}
            className="flex w-full items-center gap-2 px-3 py-2.5 sm:py-1.5 hover:bg-slate-100 cursor-pointer"
          >
            <Columns3 className="h-3.5 w-3.5 text-slate-500" />
            {selectedColCount > 1 ? `Insert ${selectedColCount} columns left` : 'Insert column left'}
          </button>
          <button
            type="button"
            onClick={() => {
              onDeleteCol();
              setOpenMenu(null);
            }}
            className="flex w-full items-center gap-2 px-3 py-2.5 sm:py-1.5 text-red-600 hover:bg-red-50 cursor-pointer"
          >
            <Trash2 className="h-3.5 w-3.5" />
            Delete active column
          </button>
        </div>
      )}
    </div>
  );
});
