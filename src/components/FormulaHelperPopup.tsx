import { X } from 'lucide-react';
import React, { useEffect, useRef } from 'react';
import {
  type FormulaDoc,
  type FormulaHelperAnalysis,
  formatParamSignature,
} from '../spreadsheet/formulaDocs';

interface FormulaHelperPopupProps {
  analysis: FormulaHelperAnalysis;
  activeIndex: number;
  onHoverIndex: (index: number) => void;
  onSelectFunction: (fn: FormulaDoc) => void;
  onClose: () => void;
}

export const FormulaHelperPopup: React.FC<FormulaHelperPopupProps> = ({
  analysis,
  activeIndex,
  onHoverIndex,
  onSelectFunction,
  onClose,
}) => {
  const { autocomplete, signature } = analysis;
  const listRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!autocomplete || !listRef.current) return;
    const item = listRef.current.querySelector(`[data-helper-idx="${activeIndex}"]`) as HTMLElement | null;
    if (item) {
      item.scrollIntoView({ block: 'nearest' });
    }
  }, [activeIndex, autocomplete]);

  if (!autocomplete && !signature) return null;

  return (
    <div
      className="absolute left-2 sm:left-20 right-2 sm:right-auto top-11 sm:top-9 z-40 sm:w-[460px] max-w-[calc(100vw-16px)] max-h-[45vh] sm:max-h-[420px] overflow-y-auto rounded-lg border border-slate-200 bg-white shadow-xl"
      role="dialog"
      aria-label="Formula helper"
      onMouseDown={(e) => {
        // Keep focus inside the active formula bar or cell editor
        e.preventDefault();
      }}
      onTouchStart={(e) => {
        e.stopPropagation();
      }}
    >
      {/* Active Function Parameter Guide */}
      {signature && (
        <div className={autocomplete ? 'border-b border-slate-200' : ''}>
          <div className="flex items-start justify-between gap-2 bg-slate-50/80 px-3 py-2 border-b border-slate-100">
            <div className="min-w-0">
              <div className="font-mono text-xs leading-relaxed break-words">
                <span className="font-semibold text-slate-900">{signature.fn.name}</span>
                <span className="text-slate-400">(</span>
                {signature.fn.params.length === 0 ? (
                  <span className="text-slate-400 italic">no arguments</span>
                ) : (
                  signature.fn.params.map((param, idx) => {
                    const isCurrent = idx === signature.activeParamIndex;
                    return (
                      <React.Fragment key={param.name}>
                        {idx > 0 && <span className="text-slate-400">, </span>}
                        <span
                          className={
                            isCurrent
                              ? 'rounded bg-[#D1FAE5] px-1 py-0.5 font-semibold text-[#065F46]'
                              : 'text-slate-600'
                          }
                        >
                          {formatParamSignature(param)}
                        </span>
                      </React.Fragment>
                    );
                  })
                )}
                <span className="text-slate-400">)</span>
              </div>
              <p className="mt-0.5 text-[11px] text-slate-500">{signature.fn.summary}</p>
            </div>
            <button
              type="button"
              onClick={onClose}
              className="shrink-0 inline-flex h-8 w-8 sm:h-6 sm:w-6 items-center justify-center rounded-md text-slate-400 hover:bg-slate-200/70 hover:text-slate-700 cursor-pointer"
              title="Close formula helper"
              aria-label="Close formula helper"
            >
              <X className="h-4 w-4 sm:h-3.5 sm:w-3.5" />
            </button>
          </div>

          {!autocomplete && signature.fn.params.length > 0 && (
            <div className="max-h-52 overflow-y-auto px-2 py-1.5 grid-scroll">
              <div className="space-y-0.5">
                {signature.fn.params.map((param, idx) => {
                  const isCurrent = idx === signature.activeParamIndex;
                  return (
                    <div
                      key={param.name}
                      className={`flex items-baseline gap-2 rounded-md px-2 py-1 text-[11px] ${
                        isCurrent
                          ? 'bg-[#ECFDF5] text-[#065F46]'
                          : 'text-slate-600'
                      }`}
                    >
                      <span
                        className={`w-4 shrink-0 font-mono text-[10px] tabular-nums ${
                          isCurrent ? 'font-bold text-[#0D6E52]' : 'text-slate-400'
                        }`}
                      >
                        {idx + 1}.
                      </span>
                      <span className={`font-mono shrink-0 ${isCurrent ? 'font-semibold' : 'font-medium text-slate-800'}`}>
                        {param.name}
                        {param.optional ? ' (opt.)' : ''}
                      </span>
                      <span className={isCurrent ? 'text-[#065F46]/90' : 'text-slate-500'}>
                        {param.desc}
                      </span>
                    </div>
                  );
                })}
              </div>
            </div>
          )}

          {!autocomplete && (
            <div className="flex items-center justify-between gap-2 border-t border-slate-100 bg-slate-50/50 px-3 py-1.5 text-[11px]">
              <span className="truncate font-mono text-slate-500">
                <span className="font-sans text-slate-400 mr-1.5">Example:</span>
                {signature.fn.example}
              </span>
              <span className="shrink-0 text-[10px] text-slate-400 tabular-nums">
                Arg {signature.argIndex + 1}
              </span>
            </div>
          )}
        </div>
      )}

      {/* Autocomplete Suggestions List */}
      {autocomplete && (
        <div>
          {!signature && (
            <div className="flex items-center justify-between gap-2 border-b border-slate-100 bg-slate-50/80 px-3 py-1.5">
              <span className="text-[11px] font-medium text-slate-500">
                {autocomplete.prefix
                  ? `Formulas matching “${autocomplete.prefix}”`
                  : 'Popular formulas — type to filter'}
              </span>
              <button
                type="button"
                onClick={onClose}
                className="inline-flex h-8 w-8 sm:h-6 sm:w-6 items-center justify-center rounded-md text-slate-400 hover:bg-slate-200/70 hover:text-slate-700 cursor-pointer"
                title="Close formula helper"
                aria-label="Close formula helper"
              >
                <X className="h-4 w-4 sm:h-3.5 sm:w-3.5" />
              </button>
            </div>
          )}

          <div ref={listRef} className="max-h-60 overflow-y-auto py-1 grid-scroll">
            {autocomplete.matches.map((fn, idx) => {
              const isHighlighted = idx === activeIndex;
              return (
                <button
                  key={fn.name}
                  type="button"
                  data-helper-idx={idx}
                  onMouseEnter={() => onHoverIndex(idx)}
                  onClick={() => onSelectFunction(fn)}
                  className={`flex w-full flex-col gap-0.5 px-3 py-1.5 text-left transition-colors cursor-pointer ${
                    isHighlighted ? 'bg-[#ECFDF5]' : 'hover:bg-slate-50'
                  }`}
                >
                  <div className="flex items-baseline justify-between gap-2">
                    <span className="font-mono text-xs truncate">
                      <span className={`font-semibold ${isHighlighted ? 'text-[#065F46]' : 'text-slate-900'}`}>
                        {fn.name}
                      </span>
                      <span className="text-slate-400">
                        ({fn.params.map(formatParamSignature).join(', ')})
                      </span>
                    </span>
                    <span className="shrink-0 text-[10px] font-medium text-slate-400">
                      {fn.category}
                    </span>
                  </div>
                  <span className="text-[11px] text-slate-500 truncate">{fn.summary}</span>
                </button>
              );
            })}
          </div>

          <div className="flex items-center justify-between border-t border-slate-100 bg-slate-50/50 px-3 py-1 text-[10px] text-slate-400">
            <span>↑↓ navigate · Tab or click to insert</span>
            <span>ESC / × to close</span>
          </div>
        </div>
      )}
    </div>
  );
};
