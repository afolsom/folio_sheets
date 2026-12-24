import { Columns3, Hash, Table2 } from 'lucide-react';
import React, { useEffect, useRef } from 'react';
import type { SqlAutocompleteResult, SqlSuggestion } from '../spreadsheet/sqlAutocomplete';

export interface CaretCoords {
  top: number;
  left: number;
  lineHeight: number;
}

const MIRROR_STYLE_PROPS: Array<keyof CSSStyleDeclaration> = [
  'boxSizing',
  'fontFamily',
  'fontSize',
  'fontStyle',
  'fontWeight',
  'letterSpacing',
  'lineHeight',
  'paddingTop',
  'paddingRight',
  'paddingBottom',
  'paddingLeft',
  'borderTopWidth',
  'borderRightWidth',
  'borderBottomWidth',
  'borderLeftWidth',
  'textIndent',
  'textTransform',
  'wordSpacing',
  'tabSize',
];

/**
 * Compute pixel coordinates (relative to the textarea's top-left corner)
 * of the caret at `position` inside a textarea.
 */
export function getTextareaCaretCoords(textarea: HTMLTextAreaElement, position: number): CaretCoords {
  const computed = window.getComputedStyle(textarea);
  const mirror = document.createElement('div');
  mirror.style.position = 'fixed';
  mirror.style.visibility = 'hidden';
  mirror.style.pointerEvents = 'none';
  mirror.style.top = '-9999px';
  mirror.style.left = '-9999px';
  mirror.style.whiteSpace = 'pre-wrap';
  mirror.style.wordWrap = 'break-word';
  mirror.style.overflowWrap = 'break-word';
  mirror.style.width = `${textarea.clientWidth}px`;

  for (const prop of MIRROR_STYLE_PROPS) {
    (mirror.style as unknown as Record<string, string>)[prop as string] =
      computed[prop as keyof CSSStyleDeclaration] as string;
  }

  mirror.textContent = textarea.value.slice(0, position);
  const marker = document.createElement('span');
  marker.textContent = textarea.value.slice(position) || '.';
  mirror.appendChild(marker);

  document.body.appendChild(mirror);
  const lineHeight = parseFloat(computed.lineHeight) || parseFloat(computed.fontSize) * 1.4 || 18;
  const top = marker.offsetTop - textarea.scrollTop;
  const left = marker.offsetLeft - textarea.scrollLeft;
  document.body.removeChild(mirror);

  return { top, left, lineHeight };
}

interface SqlAutocompletePopupProps {
  result: SqlAutocompleteResult;
  activeIndex: number;
  coords: CaretCoords;
  containerWidth: number;
  onSelect: (item: SqlSuggestion) => void;
  onHover: (index: number) => void;
}

export const SqlAutocompletePopup: React.FC<SqlAutocompletePopupProps> = ({
  result,
  activeIndex,
  coords,
  containerWidth,
  onSelect,
  onHover,
}) => {
  const listRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    const activeEl = listRef.current?.querySelector<HTMLElement>(
      `[data-sql-ac-idx="${activeIndex}"]`,
    );
    activeEl?.scrollIntoView({ block: 'nearest' });
  }, [activeIndex, result.items]);

  const popupWidth = Math.min(320, Math.max(220, containerWidth - 8));
  const clampedLeft = Math.max(0, Math.min(coords.left, Math.max(0, containerWidth - popupWidth)));
  const top = Math.max(0, coords.top + coords.lineHeight + 2);

  return (
    <div
      role="listbox"
      aria-label={result.contextLabel}
      style={{ top, left: clampedLeft, width: popupWidth }}
      className="absolute z-40 rounded-lg border border-slate-200 bg-white shadow-xl overflow-hidden"
      onMouseDown={(e) => {
        // Keep focus inside textarea when clicking an item
        e.preventDefault();
      }}
    >
      <div className="flex items-center justify-between border-b border-slate-100 bg-slate-50 px-2.5 py-1 text-[10px] font-semibold uppercase tracking-wider text-slate-500">
        <span className="truncate">{result.contextLabel}</span>
        <span className="font-normal normal-case text-slate-400 shrink-0 ml-2">
          Tab / Enter
        </span>
      </div>
      <div ref={listRef} className="max-h-52 overflow-y-auto py-1 grid-scroll">
        {result.items.map((item, idx) => {
          const isActive = idx === activeIndex;
          return (
            <button
              key={item.id}
              type="button"
              role="option"
              aria-selected={isActive}
              data-sql-ac-idx={idx}
              onMouseEnter={() => onHover(idx)}
              onClick={() => onSelect(item)}
              className={`flex w-full items-center justify-between gap-2 px-2.5 py-1.5 text-left text-xs transition-colors cursor-pointer ${
                isActive
                  ? 'bg-[#ECFDF5] text-[#065F46]'
                  : 'text-slate-700 hover:bg-slate-50'
              }`}
            >
              <span className="flex items-center gap-1.5 min-w-0">
                {item.kind === 'table' ? (
                  <Table2 className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />
                ) : item.kind === 'alias' ? (
                  <Hash className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />
                ) : (
                  <Columns3 className="h-3.5 w-3.5 shrink-0 text-slate-400" />
                )}
                <span className="font-mono font-medium truncate">{item.label}</span>
                {item.badge && (
                  <span
                    className={`rounded px-1 py-0.5 text-[9px] font-semibold uppercase tracking-wide shrink-0 ${
                      isActive
                        ? 'bg-[#D1FAE5] text-[#065F46]'
                        : 'bg-slate-100 text-slate-500'
                    }`}
                  >
                    {item.badge}
                  </span>
                )}
              </span>
              <span className="text-[10px] text-slate-400 font-mono truncate shrink-0 max-w-[110px]">
                {item.detail}
              </span>
            </button>
          );
        })}
      </div>
    </div>
  );
};
