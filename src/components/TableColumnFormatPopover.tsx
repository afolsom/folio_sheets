import {
  Calendar,
  CalendarClock,
  Check,
  Clock,
  DollarSign,
  Hash,
  Percent,
  SlidersHorizontal,
  Timer,
  Type,
  X,
} from 'lucide-react';
import React, { useEffect, useMemo, useRef } from 'react';
import type { NumberFormatType } from '../spreadsheet/types';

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
  onClose: () => void;
}

export const TableColumnFormatPopover: React.FC<TableColumnFormatPopoverProps> = ({
  tableName,
  headerText,
  currentFormat,
  anchorRect,
  onSelect,
  onClose,
}) => {
  const panelRef = useRef<HTMLDivElement>(null);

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
  const popStyle: React.CSSProperties = useMemo(() => {
    if (isMobile) return {};
    const width = 238;
    const estHeight = 365;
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
  }, [anchorRect, isMobile]);

  return (
    <div
      ref={panelRef}
      role="dialog"
      aria-label={`Column format for ${headerText || tableName}`}
      onMouseDown={(e) => e.stopPropagation()}
      onTouchStart={(e) => e.stopPropagation()}
      onClick={(e) => e.stopPropagation()}
      style={popStyle}
      className={
        isMobile
          ? 'fixed inset-x-3 bottom-3 z-50 flex max-h-[78vh] flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-2xl'
          : 'fixed z-50 flex max-h-[420px] flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-xl'
      }
    >
      <div className="flex items-center justify-between gap-2 border-b border-slate-200 bg-slate-50/70 px-3 py-2 shrink-0">
        <div className="min-w-0">
          <div className="truncate text-xs font-semibold text-slate-900">
            {headerText || 'Column format'}
          </div>
          <div className="truncate text-[10.5px] text-slate-500">
            {tableName} · applies to all rows
          </div>
        </div>
        <button
          type="button"
          onClick={onClose}
          className="rounded-md p-1 text-slate-400 hover:bg-slate-200/70 hover:text-slate-700 cursor-pointer shrink-0"
          aria-label="Close column format menu"
        >
          <X className="h-3.5 w-3.5" />
        </button>
      </div>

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
                  active
                    ? 'bg-[#0D6E52] text-white'
                    : 'bg-slate-100 text-slate-500'
                }`}
                aria-hidden="true"
              >
                <TableFormatIcon format={opt.value} className="h-3 w-3" />
              </span>
              <span className="flex-1 min-w-0 truncate text-xs font-medium">
                {opt.label}
              </span>
              <span className="shrink-0 text-[10.5px] font-mono text-slate-400 tabular-nums">
                {opt.example}
              </span>
              {active && <Check className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />}
            </button>
          );
        })}
      </div>
    </div>
  );
};
