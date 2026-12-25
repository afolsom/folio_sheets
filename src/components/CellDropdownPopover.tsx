import { Check, Pencil, Search, Settings2, X } from 'lucide-react';
import React, { useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { getDropdownColorPreset } from '../spreadsheet/dropdownUtils';
import type { CellDropdown } from '../spreadsheet/types';

interface CellDropdownPopoverProps {
  dropdown: CellDropdown;
  currentValue: string;
  anchorRect: DOMRect;
  onSelect: (value: string) => void;
  onEditCustom: () => void;
  onManageDropdown: (dropdownId: string) => void;
  onClose: () => void;
}

export const CellDropdownPopover: React.FC<CellDropdownPopoverProps> = ({
  dropdown,
  currentValue,
  anchorRect,
  onSelect,
  onEditCustom,
  onManageDropdown,
  onClose,
}) => {
  const panelRef = useRef<HTMLDivElement>(null);
  const searchRef = useRef<HTMLInputElement>(null);
  const [query, setQuery] = useState('');
  const [activeIndex, setActiveIndex] = useState<number>(-1);
  const [pos, setPos] = useState<{ left: number; top: number; width: number }>({
    left: anchorRect.left,
    top: anchorRect.bottom + 4,
    width: Math.max(190, Math.min(260, anchorRect.width + 24)),
  });

  const showSearch = dropdown.options.length > 6;

  const filteredOptions = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return dropdown.options;
    return dropdown.options.filter((opt) => opt.label.toLowerCase().includes(q));
  }, [dropdown.options, query]);

  useLayoutEffect(() => {
    const el = panelRef.current;
    const width = Math.max(196, Math.min(264, anchorRect.width + 24));
    const estHeight = el ? el.getBoundingClientRect().height : 220;
    const margin = 8;
    const left = Math.max(margin, Math.min(anchorRect.left, window.innerWidth - width - margin));
    const fitsBelow = anchorRect.bottom + 4 + estHeight <= window.innerHeight - margin;
    const top = fitsBelow
      ? anchorRect.bottom + 4
      : Math.max(margin, anchorRect.top - estHeight - 4);
    setPos({ left, top, width });
  }, [anchorRect, filteredOptions.length]);

  useEffect(() => {
    if (showSearch) {
      requestAnimationFrame(() => searchRef.current?.focus());
    }
    const curLower = currentValue.trim().toLowerCase();
    const matchedIdx = dropdown.options.findIndex(
      (opt) => opt.label.trim().toLowerCase() === curLower,
    );
    setActiveIndex(matchedIdx);
  }, [showSearch, currentValue, dropdown.options]);

  useEffect(() => {
    const onPointerDown = (e: MouseEvent | TouchEvent) => {
      const target = e.target as Node | null;
      if (panelRef.current && target && panelRef.current.contains(target)) return;
      onClose();
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        onClose();
        return;
      }
      if (e.key === 'ArrowDown' && filteredOptions.length > 0) {
        e.preventDefault();
        e.stopPropagation();
        setActiveIndex((prev) => (prev + 1) % filteredOptions.length);
      } else if (e.key === 'ArrowUp' && filteredOptions.length > 0) {
        e.preventDefault();
        e.stopPropagation();
        setActiveIndex((prev) =>
          prev <= 0 ? filteredOptions.length - 1 : prev - 1,
        );
      } else if (e.key === 'Enter' && activeIndex >= 0 && filteredOptions[activeIndex]) {
        e.preventDefault();
        e.stopPropagation();
        onSelect(filteredOptions[activeIndex].label);
      }
    };
    const onResizeOrScroll = () => onClose();

    window.addEventListener('mousedown', onPointerDown, true);
    window.addEventListener('touchstart', onPointerDown, true);
    window.addEventListener('keydown', onKeyDown, true);
    window.addEventListener('resize', onResizeOrScroll);
    return () => {
      window.removeEventListener('mousedown', onPointerDown, true);
      window.removeEventListener('touchstart', onPointerDown, true);
      window.removeEventListener('keydown', onKeyDown, true);
      window.removeEventListener('resize', onResizeOrScroll);
    };
  }, [filteredOptions, activeIndex, onSelect, onClose]);

  const curLower = currentValue.trim().toLowerCase();

  return createPortal(
    <div
      ref={panelRef}
      role="listbox"
      aria-label={`Choose ${dropdown.name}`}
      style={{ left: pos.left, top: pos.top, width: pos.width }}
      onMouseDown={(e) => e.stopPropagation()}
      onClick={(e) => e.stopPropagation()}
      className="fixed z-[1180] flex max-h-[320px] flex-col overflow-hidden rounded-lg border border-slate-200 bg-white shadow-xl ring-1 ring-black/5 select-none"
    >
      <div className="flex items-center justify-between border-b border-slate-100 px-2.5 py-1.5 bg-slate-50/70">
        <span className="truncate text-[10px] font-semibold uppercase tracking-wide text-slate-500">
          {dropdown.name}
        </span>
        <button
          type="button"
          onClick={onClose}
          className="rounded p-0.5 text-slate-400 hover:bg-slate-200/70 hover:text-slate-600 cursor-pointer"
          aria-label="Close dropdown"
        >
          <X className="h-3 w-3" />
        </button>
      </div>

      {showSearch && (
        <div className="border-b border-slate-100 p-1.5">
          <div className="flex items-center gap-1.5 rounded-md border border-slate-200 bg-slate-50 px-2 py-1 focus-within:border-[#0D6E52] focus-within:bg-white">
            <Search className="h-3 w-3 text-slate-400 shrink-0" />
            <input
              ref={searchRef}
              value={query}
              onChange={(e) => {
                setQuery(e.target.value);
                setActiveIndex(0);
              }}
              placeholder="Filter options…"
              className="w-full bg-transparent text-base sm:text-xs text-slate-800 placeholder:text-slate-400 focus:outline-none"
            />
          </div>
        </div>
      )}

      <div className="flex-1 overflow-y-auto py-1 grid-scroll">
        {filteredOptions.length === 0 ? (
          <div className="px-3 py-3 text-center text-xs text-slate-400">
            {dropdown.options.length === 0 ? 'No options yet' : 'No matching options'}
          </div>
        ) : (
          filteredOptions.map((opt, idx) => {
            const preset = getDropdownColorPreset(opt.color);
            const isSelected = curLower !== '' && opt.label.trim().toLowerCase() === curLower;
            const isActive = activeIndex === idx;
            return (
              <button
                key={opt.id}
                type="button"
                role="option"
                aria-selected={isSelected}
                onMouseEnter={() => setActiveIndex(idx)}
                onClick={() => onSelect(opt.label)}
                className={`flex w-full items-center justify-between gap-2 px-2.5 py-1.5 text-left transition-colors cursor-pointer ${
                  isActive ? 'bg-slate-100' : 'hover:bg-slate-50'
                }`}
              >
                <span
                  className="inline-flex max-w-full items-center truncate rounded-full border px-2 py-0.5 text-xs font-medium leading-tight"
                  style={{
                    backgroundColor: preset.bg,
                    borderColor: preset.border,
                    color: preset.text,
                  }}
                >
                  {opt.label}
                </span>
                {isSelected && <Check className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />}
              </button>
            );
          })
        )}
      </div>

      <div className="flex items-center justify-between gap-1 border-t border-slate-100 bg-slate-50/70 px-1.5 py-1">
        <div className="flex items-center gap-0.5">
          {currentValue !== '' && (
            <button
              type="button"
              onClick={() => onSelect('')}
              className="rounded px-2 py-1 text-[11px] font-medium text-slate-500 hover:bg-slate-200/70 hover:text-slate-800 cursor-pointer"
            >
              Clear
            </button>
          )}
          <button
            type="button"
            onClick={onEditCustom}
            className="inline-flex items-center gap-1 rounded px-2 py-1 text-[11px] font-medium text-slate-500 hover:bg-slate-200/70 hover:text-slate-800 cursor-pointer"
            title="Type a custom value or formula"
          >
            <Pencil className="h-2.5 w-2.5" />
            Type
          </button>
        </div>
        <button
          type="button"
          onClick={() => onManageDropdown(dropdown.id)}
          className="inline-flex items-center gap-1 rounded px-2 py-1 text-[11px] font-medium text-[#0D6E52] hover:bg-[#ECFDF5] cursor-pointer"
        >
          <Settings2 className="h-3 w-3" />
          Edit
        </button>
      </div>
    </div>,
    document.body,
  );
};
