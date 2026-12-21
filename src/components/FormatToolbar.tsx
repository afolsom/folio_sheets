import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  ArrowDownZA,
  ArrowUpAZ,
  BarChart3,
  Bold,
  BookOpen,
  Database,
  Download,
  Eraser,
  Filter,
  Grid,
  Italic,
  PaintBucket,
  Pin,
  Redo2,
  Rows3,
  Columns3,
  Search,
  Strikethrough,
  TableCellsMerge,
  TableCellsSplit,
  Trash2,
  Type,
  Underline,
  Undo2,
  Upload,
  WrapText,
} from 'lucide-react';
import React, { useEffect, useRef, useState } from 'react';
import type { BorderPreset, CellStyle, HorizontalAlign, NumberFormatType } from '../spreadsheet/types';

interface FormatToolbarProps {
  activeStyle: CellStyle;
  canUndo: boolean;
  canRedo: boolean;
  frozenRows: number;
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
  onToggleFreeze: () => void;
  filterActive: boolean;
  filterCount: number;
  onToggleFilter: () => void;
  onOpenFind: () => void;
  chartCount: number;
  onOpenCharts: () => void;
  onOpenFunctionDocs: () => void;
  onOpenSqlite: () => void;
  onImportCsv: () => void;
  onExportCsv: () => void;
}

const TEXT_COLORS = [
  { label: 'Default', value: '' },
  { label: 'Slate', value: '#0F172A' },
  { label: 'Muted', value: '#475569' },
  { label: 'Emerald', value: '#065F46' },
  { label: 'Blue', value: '#1D4ED8' },
  { label: 'Amber', value: '#B45309' },
  { label: 'Red', value: '#B91C1C' },
];

const FILL_COLORS = [
  { label: 'None', value: '' },
  { label: 'Cloud', value: '#F1F5F9' },
  { label: 'Mint', value: '#ECFDF5' },
  { label: 'Sky', value: '#EFF6FF' },
  { label: 'Cream', value: '#FEFCE8' },
  { label: 'Amber', value: '#FEF3C7' },
  { label: 'Rose', value: '#FEF2F2' },
];

const NUM_FORMATS: { value: NumberFormatType; label: string }[] = [
  { value: 'auto', label: 'Auto' },
  { value: 'number', label: '1,234.56' },
  { value: 'integer', label: '1,235' },
  { value: 'currency', label: '$ Currency' },
  { value: 'percent', label: '% Percent' },
  { value: 'text', label: 'Plain text' },
];

export const FormatToolbar: React.FC<FormatToolbarProps> = ({
  activeStyle,
  canUndo,
  canRedo,
  frozenRows,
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
  onToggleFreeze,
  filterActive,
  filterCount,
  onToggleFilter,
  onOpenFind,
  chartCount,
  onOpenCharts,
  onOpenFunctionDocs,
  onOpenSqlite,
  onImportCsv,
  onExportCsv,
}) => {
  const [openMenu, setOpenMenu] = useState<'text' | 'fill' | 'border' | 'rows' | null>(null);
  const barRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    const close = (e: MouseEvent | TouchEvent) => {
      if (barRef.current && !barRef.current.contains(e.target as Node)) {
        setOpenMenu(null);
      }
    };
    if (openMenu) {
      document.addEventListener('mousedown', close);
      document.addEventListener('touchstart', close);
      return () => {
        document.removeEventListener('mousedown', close);
        document.removeEventListener('touchstart', close);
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
      className="relative flex items-center gap-0.5 overflow-x-auto no-scrollbar border-b border-slate-200 bg-slate-50 px-2 py-1"
    >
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
        onClick={() => setOpenMenu(openMenu === 'text' ? null : 'text')}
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
        onClick={() => setOpenMenu(openMenu === 'fill' ? null : 'fill')}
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
        onClick={() => setOpenMenu(openMenu === 'border' ? null : 'border')}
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
        onClick={() => onSetAlign('left')}
        className={`${btnBase} ${activeStyle.align === 'left' ? btnActive : ''}`}
        title="Align left"
        aria-label="Align left"
      >
        <AlignLeft className="h-3.5 w-3.5" />
      </button>
      <button
        type="button"
        onClick={() => onSetAlign('center')}
        className={`${btnBase} ${activeStyle.align === 'center' ? btnActive : ''}`}
        title="Align center"
        aria-label="Align center"
      >
        <AlignCenter className="h-3.5 w-3.5" />
      </button>
      <button
        type="button"
        onClick={() => onSetAlign('right')}
        className={`${btnBase} ${activeStyle.align === 'right' ? btnActive : ''}`}
        title="Align right"
        aria-label="Align right"
      >
        <AlignRight className="h-3.5 w-3.5" />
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
        onClick={() => setOpenMenu(openMenu === 'rows' ? null : 'rows')}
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
        onClick={() => onSortCol(true)}
        className={btnBase}
        title="Sort column A to Z"
        aria-label="Sort ascending"
      >
        <ArrowUpAZ className="h-3.5 w-3.5" />
      </button>
      <button
        type="button"
        onClick={() => onSortCol(false)}
        className={btnBase}
        title="Sort column Z to A"
        aria-label="Sort descending"
      >
        <ArrowDownZA className="h-3.5 w-3.5" />
      </button>
      <button
        type="button"
        onClick={onToggleFreeze}
        className={`${btnBase} ${frozenRows > 0 ? btnActive : ''}`}
        title={frozenRows > 0 ? 'Unfreeze top row' : 'Freeze top row'}
        aria-label="Freeze top row"
      >
        <Pin className="h-3.5 w-3.5" />
      </button>
      <button
        type="button"
        onClick={onToggleFilter}
        className={`inline-flex h-9 sm:h-7 shrink-0 items-center gap-1 rounded-md px-2.5 sm:px-2 text-xs font-medium transition-colors cursor-pointer ${
          filterActive
            ? 'bg-[#D1FAE5] text-[#065F46] hover:bg-[#A7F3D0]'
            : 'text-slate-700 hover:bg-slate-200/80 active:bg-slate-200'
        }`}
        title={filterActive ? 'Turn off range filter' : 'Filter selected range'}
        aria-label="Filter range"
        aria-pressed={filterActive}
      >
        <Filter className="h-3.5 w-3.5" />
        <span className="hidden sm:inline">
          {filterCount > 0 ? `Filter (${filterCount})` : 'Filter'}
        </span>
      </button>
      <button
        type="button"
        onClick={onOpenFind}
        className={btnBase}
        title="Find and replace (Ctrl+F)"
        aria-label="Find and replace"
      >
        <Search className="h-3.5 w-3.5" />
      </button>

      <div className="flex-1 min-w-2" />

      {/* Charts, Function Reference, SQLite & CSV Import / Export */}
      <button
        type="button"
        onClick={onOpenCharts}
        className={`inline-flex h-9 sm:h-7 shrink-0 items-center gap-1.5 rounded-md border px-2.5 text-xs font-medium whitespace-nowrap cursor-pointer mr-1 ${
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
        onClick={onOpenFunctionDocs}
        className="inline-flex h-9 sm:h-7 shrink-0 items-center gap-1.5 rounded-md border border-slate-200 bg-white px-2.5 text-xs font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] active:bg-slate-50 whitespace-nowrap cursor-pointer mr-1"
        title="Searchable function documentation"
        aria-label="Function documentation"
      >
        <BookOpen className="h-3.5 w-3.5" />
        <span className="hidden sm:inline">Functions</span>
      </button>
      <button
        type="button"
        onClick={onOpenSqlite}
        className="inline-flex h-9 sm:h-7 shrink-0 items-center gap-1.5 rounded-md border border-slate-200 bg-white px-2.5 text-xs font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] active:bg-slate-50 whitespace-nowrap cursor-pointer"
        title="Connect SQLite database and run SQL queries"
      >
        <Database className="h-3.5 w-3.5" />
        <span>SQLite</span>
      </button>
      <button
        type="button"
        onClick={onImportCsv}
        className="inline-flex h-9 sm:h-7 shrink-0 items-center gap-1.5 rounded-md border border-slate-200 bg-white px-2.5 text-xs font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] active:bg-slate-50 whitespace-nowrap cursor-pointer ml-1"
        title="Import CSV file"
      >
        <Upload className="h-3.5 w-3.5" />
        <span>Import</span>
      </button>
      <button
        type="button"
        onClick={onExportCsv}
        className="inline-flex h-9 sm:h-7 shrink-0 items-center gap-1.5 rounded-md border border-slate-200 bg-white px-2.5 text-xs font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] active:bg-slate-50 whitespace-nowrap cursor-pointer ml-1"
        title="Export active sheet as CSV"
      >
        <Download className="h-3.5 w-3.5" />
        <span>CSV</span>
      </button>

      {/* Popover Menus rendered relative to fixed viewport so overflow-x-auto never clips them */}
      {openMenu === 'text' && (
        <div className="fixed inset-x-3 top-[102px] sm:inset-x-auto sm:top-[88px] sm:left-80 z-40 rounded-lg border border-slate-200 bg-white p-2.5 sm:p-2 shadow-lg">
          <div className="text-[11px] font-medium text-slate-500 px-1 mb-1.5">Text color</div>
          <div className="flex items-center justify-between sm:justify-start gap-2 sm:gap-1.5">
            {TEXT_COLORS.map((c) => (
              <button
                key={c.label}
                type="button"
                title={c.label}
                onClick={() => {
                  onSetColor(c.value || undefined);
                  setOpenMenu(null);
                }}
                className="h-8 w-8 sm:h-6 sm:w-6 rounded-md border border-slate-300 flex items-center justify-center hover:scale-110 transition-transform cursor-pointer"
                style={{ backgroundColor: c.value || '#0F172A' }}
              />
            ))}
          </div>
        </div>
      )}

      {openMenu === 'fill' && (
        <div className="fixed inset-x-3 top-[102px] sm:inset-x-auto sm:top-[88px] sm:left-80 z-40 rounded-lg border border-slate-200 bg-white p-2.5 sm:p-2 shadow-lg">
          <div className="text-[11px] font-medium text-slate-500 px-1 mb-1.5">Cell fill</div>
          <div className="flex items-center justify-between sm:justify-start gap-2 sm:gap-1.5">
            {FILL_COLORS.map((c) => (
              <button
                key={c.label}
                type="button"
                title={c.label}
                onClick={() => {
                  onSetBg(c.value || undefined);
                  setOpenMenu(null);
                }}
                className="h-8 w-8 sm:h-6 sm:w-6 rounded-md border border-slate-300 hover:scale-110 transition-transform cursor-pointer"
                style={{ backgroundColor: c.value || '#FFFFFF' }}
              />
            ))}
          </div>
        </div>
      )}

      {openMenu === 'border' && (
        <div className="fixed inset-x-3 top-[102px] sm:inset-x-auto sm:top-[88px] sm:left-96 sm:w-44 z-40 rounded-lg border border-slate-200 bg-white py-1 shadow-lg text-sm sm:text-xs text-slate-700">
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

      {openMenu === 'rows' && (
        <div className="fixed inset-x-3 top-[102px] sm:inset-x-auto sm:top-[88px] sm:left-[480px] sm:w-48 z-40 rounded-lg border border-slate-200 bg-white py-1 shadow-lg text-sm sm:text-xs text-slate-700">
          <button
            type="button"
            onClick={() => {
              onInsertRow();
              setOpenMenu(null);
            }}
            className="flex w-full items-center gap-2 px-3 py-2.5 sm:py-1.5 hover:bg-slate-100 cursor-pointer"
          >
            <Rows3 className="h-3.5 w-3.5 text-slate-500" />
            Insert row above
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
            Insert column left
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
};
