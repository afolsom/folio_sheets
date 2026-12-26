import {
  Calendar,
  CalendarClock,
  Check,
  ChevronDownSquare,
  Clock,
  DollarSign,
  FunctionSquare,
  Hash,
  Percent,
  Plus,
  SlidersHorizontal,
  Timer,
  Type,
  X,
} from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import { getDropdownColorPreset } from '../spreadsheet/dropdownUtils';
import type { CellDropdown, NumberFormatType } from '../spreadsheet/types';

export interface TableFormatOption {
  value: NumberFormatType;
  label: string;
  example: string;
}

export const TABLE_FORMAT_OPTIONS: TableFormatOption[] = [
  { value: 'auto', label: 'Auto', example: 'General' },
  { value: 'number', label: 'Number', example: '1,234.56' },
  { value: 'integer', label: 'Integer', example: '1,235' },
  { value: 'currency', label: 'Currency', example: '$1,234.56' },
  { value: 'percent', label: 'Percent', example: '12.5%' },
  { value: 'date', label: 'Date', example: 'Dec 24, 2026' },
  { value: 'datetime', label: 'Date & Time', example: 'Dec 24, 2026 5:21 PM' },
  { value: 'time', label: 'Time', example: '5:21 PM' },
  { value: 'timestamp', label: 'Timestamp', example: '2026-12-24 17:21:00' },
  { value: 'text', label: 'Plain text', example: 'Abc' },
];

export function getTableFormatMeta(format?: NumberFormatType): TableFormatOption {
  const target = format ?? 'auto';
  return TABLE_FORMAT_OPTIONS.find((opt) => opt.value === target) ?? TABLE_FORMAT_OPTIONS[0];
}

export const TableFormatIcon: React.FC<{
  format?: NumberFormatType;
  className?: string;
}> = ({ format = 'auto', className = 'h-3 w-3' }) => {
  switch (format) {
    case 'number':
      return <Hash className={className} strokeWidth={2.2} />;
    case 'integer':
      return (
        <span
          className="inline-flex items-center justify-center font-mono text-[8.5px] font-bold leading-none tracking-tighter"
          aria-hidden="true"
        >
          123
        </span>
      );
    case 'currency':
      return <DollarSign className={className} strokeWidth={2.3} />;
    case 'percent':
      return <Percent className={className} strokeWidth={2.3} />;
    case 'date':
      return <Calendar className={className} strokeWidth={2.1} />;
    case 'datetime':
      return <CalendarClock className={className} strokeWidth={2.1} />;
    case 'time':
      return <Clock className={className} strokeWidth={2.1} />;
    case 'timestamp':
      return <Timer className={className} strokeWidth={2.1} />;
    case 'text':
      return <Type className={className} strokeWidth={2.2} />;
    case 'auto':
    default:
      return <SlidersHorizontal className={className} strokeWidth={2.1} />;
  }
};

interface TableColumnFormatPopoverProps {
  tableName: string;
  headerText: string;
  currentFormat: NumberFormatType;
  anchorRect: DOMRect;
  onSelect: (format: NumberFormatType) => void;
  dropdowns?: CellDropdown[];
  currentDropdownId?: string;
  onSelectDropdownField?: (dropdownId: string | null) => void;
  onCreateDropdownForField?: () => void;
  isCalculatedField?: boolean;
  onToggleCalculatedField?: (enable: boolean) => void;
  onClose: () => void;
}

export const TableColumnFormatPopover: React.FC<TableColumnFormatPopoverProps> = ({
  tableName,
  headerText,
  currentFormat,
  anchorRect,
  onSelect,
  dropdowns = [],
  currentDropdownId,
  onSelectDropdownField,
  onCreateDropdownForField,
  isCalculatedField = false,
  onToggleCalculatedField,
  onClose,
}) => {
  const panelRef = useRef<HTMLDivElement>(null);
  const showDropdownTab = Boolean(onSelectDropdownField || onCreateDropdownForField);
  const [activeTab, setActiveTab] = useState<'format' | 'dropdown'>('format');

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        onClose();
      }
    };
    const onOutside = (e: MouseEvent | TouchEvent) => {
      const target = e.target as HTMLElement | null;
      if (target?.closest('[data-table-format-btn]')) return;
      if (panelRef.current && !panelRef.current.contains(target as Node)) {
        onClose();
      }
    };
    document.addEventListener('keydown', onKeyDown, true);
    document.addEventListener('mousedown', onOutside);
    document.addEventListener('touchstart', onOutside);
    return () => {
      document.removeEventListener('keydown', onKeyDown, true);
      document.removeEventListener('mousedown', onOutside);
      document.removeEventListener('touchstart', onOutside);
    };
  }, [onClose]);

  const isMobile = typeof window !== 'undefined' && window.innerWidth < 640;
  const hasCalcToggle = Boolean(onToggleCalculatedField);
  const popStyle: React.CSSProperties = useMemo(() => {
    if (isMobile) return {};
    const width = 252;
    const estHeight = hasCalcToggle ? 438 : 395;
    const vw = window.innerWidth;
    const vh = window.innerHeight;
    let left = anchorRect.left;
    if (left + width > vw - 12) left = vw - width - 12;
    if (left < 12) left = 12;
    let top = anchorRect.bottom + 4;
    if (top + estHeight > vh - 12) {
      top = Math.max(12, Math.min(vh - estHeight - 12, anchorRect.top - estHeight - 4));
    }
    return { left, top, width };
  }, [anchorRect, isMobile, hasCalcToggle]);

  const currentDropdown = useMemo(
    () => (currentDropdownId ? dropdowns.find((d) => d.id === currentDropdownId) : undefined),
    [dropdowns, currentDropdownId],
  );

  return (
    <div
      ref={panelRef}
      role="dialog"
      aria-label={`Column settings for ${headerText || tableName}`}
      onMouseDown={(e) => e.stopPropagation()}
      onTouchStart={(e) => e.stopPropagation()}
      onClick={(e) => e.stopPropagation()}
      style={popStyle}
      className={
        isMobile
          ? 'fixed inset-x-3 bottom-3 z-50 flex max-h-[78vh] flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-2xl'
          : 'fixed z-50 flex max-h-[488px] flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-xl'
      }
    >
      <div className="flex items-center justify-between gap-2 border-b border-slate-200 bg-slate-50/70 px-3 py-2 shrink-0">
        <div className="min-w-0">
          <div className="truncate text-xs font-semibold text-slate-900">
            {headerText || 'Column settings'}
          </div>
          <div className="truncate text-[10.5px] text-slate-500">
            {tableName} · applies to all rows
          </div>
        </div>
        <button
          type="button"
          onClick={onClose}
          className="rounded-md p-1 text-slate-400 hover:bg-slate-200/70 hover:text-slate-700 cursor-pointer shrink-0"
          aria-label="Close column menu"
        >
          <X className="h-3.5 w-3.5" />
        </button>
      </div>

      {showDropdownTab && (
        <div className="grid grid-cols-2 gap-1 border-b border-slate-200 bg-slate-50/40 p-1.5 shrink-0">
          <button
            type="button"
            onClick={() => setActiveTab('format')}
            className={`inline-flex items-center justify-center gap-1.5 rounded-md px-2 py-1 text-[11.5px] font-medium transition-colors cursor-pointer ${
              activeTab === 'format'
                ? 'bg-white text-slate-900 shadow-xs ring-1 ring-slate-200/90'
                : 'text-slate-500 hover:text-slate-800'
            }`}
          >
            <TableFormatIcon format={currentFormat} className="h-3 w-3" />
            Format
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('dropdown')}
            className={`inline-flex items-center justify-center gap-1.5 rounded-md px-2 py-1 text-[11.5px] font-medium transition-colors cursor-pointer ${
              activeTab === 'dropdown'
                ? 'bg-white text-slate-900 shadow-xs ring-1 ring-slate-200/90'
                : 'text-slate-500 hover:text-slate-800'
            }`}
          >
            <ChevronDownSquare className="h-3 w-3" />
            <span>Dropdown</span>
            {currentDropdown && (
              <span
                className="h-1.5 w-1.5 rounded-full bg-[#0D6E52]"
                aria-label={`Dropdown active: ${currentDropdown.name}`}
              />
            )}
          </button>
        </div>
      )}

      {activeTab === 'format' ? (
        <div className="overflow-y-auto p-1.5 space-y-0.5">
          {TABLE_FORMAT_OPTIONS.map((opt) => {
            const active = opt.value === currentFormat;
            return (
              <button
                key={opt.value}
                type="button"
                onClick={() => {
                  onSelect(opt.value);
                  onClose();
                }}
                className={`flex w-full items-center gap-2.5 rounded-lg px-2.5 py-1.5 text-left transition-colors cursor-pointer ${
                  active
                    ? 'bg-[#ECFDF5] text-[#065F46] dark:bg-emerald-950/50 dark:text-emerald-200'
                    : 'text-slate-700 hover:bg-slate-100'
                }`}
              >
                <span
                  className={`inline-flex h-5 w-6 shrink-0 items-center justify-center rounded ${
                    active ? 'bg-[#0D6E52] text-white' : 'bg-slate-100 text-slate-500'
                  }`}
                  aria-hidden="true"
                >
                  <TableFormatIcon format={opt.value} className="h-3 w-3" />
                </span>
                <span className="flex-1 min-w-0 truncate text-xs font-medium">{opt.label}</span>
                <span className="shrink-0 text-[10.5px] font-mono text-slate-400 tabular-nums">
                  {opt.example}
                </span>
                {active && <Check className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />}
              </button>
            );
          })}
        </div>
      ) : (
        <div className="overflow-y-auto p-1.5 space-y-0.5">
          <div className="px-2 py-1 text-[10.5px] text-slate-500">
            Setting a dropdown fills this column and all future rows.
          </div>

          <button
            type="button"
            onClick={() => {
              onSelectDropdownField?.(null);
              onClose();
            }}
            className={`flex w-full items-center gap-2.5 rounded-lg px-2.5 py-1.5 text-left transition-colors cursor-pointer ${
              !currentDropdownId
                ? 'bg-[#ECFDF5] text-[#065F46] dark:bg-emerald-950/50 dark:text-emerald-200'
                : 'text-slate-700 hover:bg-slate-100'
            }`}
          >
            <span
              className={`inline-flex h-5 w-5 shrink-0 items-center justify-center rounded ${
                !currentDropdownId ? 'bg-[#0D6E52] text-white' : 'bg-slate-100 text-slate-400'
              }`}
              aria-hidden="true"
            >
              <X className="h-3 w-3" />
            </span>
            <span className="flex-1 min-w-0 truncate text-xs font-medium">
              None (regular field)
            </span>
            {!currentDropdownId && <Check className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />}
          </button>

          {dropdowns.length > 0 && <div className="my-1 border-t border-slate-100" />}

          {dropdowns.map((dd) => {
            const active = dd.id === currentDropdownId;
            const previewOptions = dd.options.slice(0, 3);
            return (
              <button
                key={dd.id}
                type="button"
                onClick={() => {
                  onSelectDropdownField?.(dd.id);
                  onClose();
                }}
                className={`flex w-full items-center gap-2.5 rounded-lg px-2.5 py-1.5 text-left transition-colors cursor-pointer ${
                  active
                    ? 'bg-[#ECFDF5] text-[#065F46] dark:bg-emerald-950/50 dark:text-emerald-200'
                    : 'text-slate-700 hover:bg-slate-100'
                }`}
              >
                <span className="flex shrink-0 items-center -space-x-1" aria-hidden="true">
                  {previewOptions.length > 0 ? (
                    previewOptions.map((opt) => {
                      const preset = getDropdownColorPreset(opt.color);
                      return (
                        <span
                          key={opt.id}
                          className="h-3 w-3 rounded-full ring-1 ring-white"
                          style={{ backgroundColor: preset.dot }}
                        />
                      );
                    })
                  ) : (
                    <span className="h-3 w-3 rounded-full bg-slate-300 ring-1 ring-white" />
                  )}
                </span>
                <span className="flex-1 min-w-0">
                  <span className="block truncate text-xs font-medium">{dd.name}</span>
                  <span className="block text-[10px] text-slate-400 tabular-nums">
                    {dd.options.length} {dd.options.length === 1 ? 'option' : 'options'}
                  </span>
                </span>
                {active && <Check className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />}
              </button>
            );
          })}

          {dropdowns.length === 0 && (
            <div className="px-2.5 py-2 text-[11px] text-slate-400">
              No dropdowns created yet.
            </div>
          )}

          {onCreateDropdownForField && (
            <>
              <div className="my-1 border-t border-slate-100" />
              <button
                type="button"
                onClick={() => {
                  onCreateDropdownForField();
                }}
                className="flex w-full items-center gap-2 rounded-lg px-2.5 py-1.5 text-left text-xs font-medium text-[#0D6E52] transition-colors hover:bg-[#ECFDF5] cursor-pointer"
              >
                <Plus className="h-3.5 w-3.5 shrink-0" />
                Create new dropdown…
              </button>
            </>
          )}
        </div>
      )}

      {onToggleCalculatedField && (
        <div className="border-t border-slate-200 bg-slate-50/70 p-1.5 shrink-0">
          <button
            type="button"
            onClick={() => {
              onToggleCalculatedField(!isCalculatedField);
              onClose();
            }}
            className={`flex w-full items-center gap-2 rounded-lg px-2.5 py-1.5 text-left text-xs font-medium whitespace-nowrap transition-colors cursor-pointer ${
              isCalculatedField
                ? 'text-slate-700 hover:bg-slate-200/70'
                : 'text-[#065F46] hover:bg-[#ECFDF5]'
            }`}
          >
            <FunctionSquare className="h-3.5 w-3.5 shrink-0" />
            <span className="flex-1 min-w-0 truncate">
              {isCalculatedField ? 'Convert to standard field' : 'Convert to calculated field'}
            </span>
            {isCalculatedField && (
              <span
                className="inline-flex shrink-0 items-center justify-center rounded bg-[#ECFDF5] px-1 py-[1px] font-mono text-[9.5px] font-bold italic leading-none text-[#065F46] ring-1 ring-inset ring-[#0D6E52]/25"
                aria-hidden="true"
              >
                fx
              </span>
            )}
          </button>
        </div>
      )}
    </div>
  );
};
