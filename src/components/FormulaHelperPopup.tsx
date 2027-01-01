import { BookOpen, Columns3, FunctionSquare, Hash, Table2, Tag, X } from 'lucide-react';
import React, { useEffect, useRef } from 'react';
import {
  type FormulaAutocompleteItem,
  type FormulaHelperAnalysis,
  formatParamSignature,
} from '../spreadsheet/formulaDocs';

interface FormulaHelperPopupProps {
  analysis: FormulaHelperAnalysis;
  activeIndex: number;
  onHoverIndex: (index: number) => void;
  onSelectItem: (item: FormulaAutocompleteItem) => void;
  onOpenDocs?: (fnName: string) => void;
  onClose: () => void;
}

export const FormulaHelperPopup: React.FC<FormulaHelperPopupProps> = ({
  analysis,
  activeIndex,
  onHoverIndex,
  onSelectItem,
  onOpenDocs,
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
            <div className="flex items-center gap-1 shrink-0">
              {onOpenDocs && !signature.fn.isCustom && (
                <button
                  type="button"
                  onClick={() => onOpenDocs(signature.fn.name)}
                  className="inline-flex h-8 sm:h-6 items-center gap-1 rounded-md border border-slate-200 bg-white px-2 text-[11px] font-medium text-slate-600 hover:border-[#0D6E52]/50 hover:bg-[#ECFDF5] hover:text-[#0D6E52] transition-colors cursor-pointer"
                  title={`Open ${signature.fn.name} documentation`}
                  aria-label={`Open ${signature.fn.name} documentation`}
                >
                  <BookOpen className="h-3 w-3" />
                  <span className="hidden sm:inline">Docs</span>
                </button>
              )}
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

      {/* Autocomplete Suggestions List (Functions, Tables & Table Fields) */}
      {autocomplete && (
        <div>
          <div className="flex items-center justify-between gap-2 border-b border-slate-100 bg-slate-50/80 px-3 py-1.5">
            <span className="text-[11px] font-medium text-slate-500 truncate">
              {autocomplete.mode === 'table-field'
                ? `Fields in table ${autocomplete.tableContextName}`
                : autocomplete.prefix
                  ? `Matches for “${autocomplete.prefix}”`
                  : signature
                    ? 'Names & tables in workbook'
                    : 'Names, tables & popular formulas'}
            </span>
            {!signature && (
              <button
                type="button"
                onClick={onClose}
                className="inline-flex h-8 w-8 sm:h-6 sm:w-6 items-center justify-center rounded-md text-slate-400 hover:bg-slate-200/70 hover:text-slate-700 cursor-pointer"
                title="Close formula helper"
                aria-label="Close formula helper"
              >
                <X className="h-4 w-4 sm:h-3.5 sm:w-3.5" />
              </button>
            )}
          </div>

          <div ref={listRef} className="max-h-60 overflow-y-auto py-1 grid-scroll">
            {autocomplete.items.map((item, idx) => {
              const isHighlighted = idx === activeIndex;

              if (item.kind === 'named-function') {
                return (
                  <button
                    key={`nf:${item.name}`}
                    type="button"
                    data-helper-idx={idx}
                    onMouseEnter={() => onHoverIndex(idx)}
                    onClick={() => onSelectItem(item)}
                    className={`flex w-full items-center gap-2.5 px-3 py-1.5 text-left transition-colors cursor-pointer ${
                      isHighlighted ? 'bg-[#ECFDF5]' : 'hover:bg-slate-50'
                    }`}
                  >
                    <FunctionSquare
                      className={`h-3.5 w-3.5 shrink-0 ${
                        isHighlighted ? 'text-[#0D6E52]' : 'text-indigo-600'
                      }`}
                    />
                    <div className="min-w-0 flex-1">
                      <div className="flex items-baseline justify-between gap-2">
                        <span
                          className={`font-mono text-xs font-semibold truncate ${
                            isHighlighted ? 'text-[#065F46]' : 'text-slate-900'
                          }`}
                        >
                          {item.signature}
                        </span>
                        <span className="shrink-0 text-[10px] font-medium text-indigo-700">
                          Custom fn
                        </span>
                      </div>
                      <span className="block text-[11px] text-slate-500 truncate">
                        {item.description ? item.description : `=${item.body}`}
                      </span>
                    </div>
                  </button>
                );
              }

              if (item.kind === 'named-range') {
                return (
                  <button
                    key={`nr:${item.name}`}
                    type="button"
                    data-helper-idx={idx}
                    onMouseEnter={() => onHoverIndex(idx)}
                    onClick={() => onSelectItem(item)}
                    className={`flex w-full items-center gap-2.5 px-3 py-1.5 text-left transition-colors cursor-pointer ${
                      isHighlighted ? 'bg-[#ECFDF5]' : 'hover:bg-slate-50'
                    }`}
                  >
                    <Tag
                      className={`h-3.5 w-3.5 shrink-0 ${
                        isHighlighted ? 'text-[#0D6E52]' : 'text-teal-600'
                      }`}
                    />
                    <div className="min-w-0 flex-1">
                      <div className="flex items-baseline justify-between gap-2">
                        <span
                          className={`font-mono text-xs font-semibold truncate ${
                            isHighlighted ? 'text-[#065F46]' : 'text-slate-900'
                          }`}
                        >
                          {item.name}
                        </span>
                        <span className="shrink-0 text-[10px] font-medium text-teal-700">
                          Name
                        </span>
                      </div>
                      <span className="block text-[11px] text-slate-500 truncate">
                        {item.sheetName} · {item.rangeLabel}
                        {item.comment ? ` — ${item.comment}` : ''}
                      </span>
                    </div>
                  </button>
                );
              }

              if (item.kind === 'table') {
                return (
                  <button
                    key={`table:${item.tableName}`}
                    type="button"
                    data-helper-idx={idx}
                    onMouseEnter={() => onHoverIndex(idx)}
                    onClick={() => onSelectItem(item)}
                    className={`flex w-full items-center gap-2.5 px-3 py-1.5 text-left transition-colors cursor-pointer ${
                      isHighlighted ? 'bg-[#ECFDF5]' : 'hover:bg-slate-50'
                    }`}
                  >
                    <Table2
                      className={`h-3.5 w-3.5 shrink-0 ${
                        isHighlighted ? 'text-[#0D6E52]' : 'text-emerald-600'
                      }`}
                    />
                    <div className="min-w-0 flex-1">
                      <div className="flex items-baseline justify-between gap-2">
                        <span
                          className={`font-mono text-xs font-semibold truncate ${
                            isHighlighted ? 'text-[#065F46]' : 'text-slate-900'
                          }`}
                        >
                          {item.tableName}
                        </span>
                        <span className="shrink-0 text-[10px] font-medium text-emerald-700">
                          Table
                        </span>
                      </div>
                      <span className="block text-[11px] text-slate-500 truncate">
                        {item.sheetName} · {item.fieldCount} fields · {item.dataRowCount} rows — type [ for fields
                      </span>
                    </div>
                  </button>
                );
              }

              if (item.kind === 'field') {
                const Icon = item.isSpecifier ? Hash : Columns3;
                return (
                  <button
                    key={`field:${item.tableName}:${item.label}`}
                    type="button"
                    data-helper-idx={idx}
                    onMouseEnter={() => onHoverIndex(idx)}
                    onClick={() => onSelectItem(item)}
                    className={`flex w-full items-center gap-2.5 px-3 py-1.5 text-left transition-colors cursor-pointer ${
                      isHighlighted ? 'bg-[#ECFDF5]' : 'hover:bg-slate-50'
                    }`}
                  >
                    <Icon
                      className={`h-3.5 w-3.5 shrink-0 ${
                        item.isSpecifier
                          ? 'text-slate-400'
                          : isHighlighted
                            ? 'text-[#0D6E52]'
                            : 'text-emerald-600'
                      }`}
                    />
                    <div className="min-w-0 flex-1">
                      <div className="flex items-baseline justify-between gap-2">
                        <span
                          className={`font-mono text-xs font-semibold truncate ${
                            isHighlighted ? 'text-[#065F46]' : 'text-slate-900'
                          }`}
                        >
                          {item.label}
                        </span>
                        <span className="shrink-0 text-[10px] font-medium text-slate-400">
                          {item.isSpecifier ? 'Selector' : 'Field'}
                        </span>
                      </div>
                      <span className="block text-[11px] text-slate-500 truncate">{item.desc}</span>
                    </div>
                  </button>
                );
              }

              const fn = item.fn;
              return (
                <div
                  key={`fn:${fn.name}`}
                  data-helper-idx={idx}
                  onMouseEnter={() => onHoverIndex(idx)}
                  className={`flex w-full items-center gap-1 pr-2 transition-colors ${
                    isHighlighted ? 'bg-[#ECFDF5]' : 'hover:bg-slate-50'
                  }`}
                >
                  <button
                    type="button"
                    onClick={() => onSelectItem(item)}
                    className="flex min-w-0 flex-1 flex-col gap-0.5 py-1.5 pl-3 pr-1 text-left cursor-pointer"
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
                  {onOpenDocs && (
                    <button
                      type="button"
                      onClick={(e) => {
                        e.stopPropagation();
                        onOpenDocs(fn.name);
                      }}
                      className="shrink-0 inline-flex h-7 w-7 sm:h-6 sm:w-6 items-center justify-center rounded-md text-slate-400 hover:bg-white hover:text-[#0D6E52] transition-colors cursor-pointer"
                      title={`Open ${fn.name} documentation`}
                      aria-label={`Open ${fn.name} documentation`}
                    >
                      <BookOpen className="h-3.5 w-3.5" />
                    </button>
                  )}
                </div>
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
