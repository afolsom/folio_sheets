import { BookOpen, Check, Copy, Search, X } from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  FORMULA_DOCS,
  type FormulaCategory,
  type FormulaDoc,
  formatParamSignature,
} from '../spreadsheet/formulaDocs';

const CATEGORIES: Array<'All' | FormulaCategory> = [
  'All',
  'Dynamic Array',
  'Logical',
  'Math',
  'Stats',
  'Text',
  'Date',
  'Lookup',
];

interface FunctionDocsModalProps {
  open: boolean;
  /** Optional function name to jump straight to when opening */
  initialFunctionName?: string | null;
  /** True when the user is currently editing a formula/cell (hides overwrite Insert button) */
  isEditing?: boolean;
  onInsertExample?: (example: string) => void;
  onClose: () => void;
}

export const FunctionDocsModal: React.FC<FunctionDocsModalProps> = ({
  open,
  initialFunctionName,
  isEditing = false,
  onInsertExample,
  onClose,
}) => {
  const [search, setSearch] = useState('');
  const [category, setCategory] = useState<'All' | FormulaCategory>('All');
  const [selectedName, setSelectedName] = useState<string>(FORMULA_DOCS[0]?.name ?? 'IF');
  const [copied, setCopied] = useState(false);
  const [mobileShowDetail, setMobileShowDetail] = useState(false);

  const searchInputRef = useRef<HTMLInputElement>(null);
  const listRef = useRef<HTMLDivElement>(null);

  const sortedDocs = useMemo(
    () => [...FORMULA_DOCS].sort((a, b) => a.name.localeCompare(b.name)),
    [],
  );

  // Sync selection & reset filters whenever the modal opens (or jumps to a target function)
  useEffect(() => {
    if (!open) return;
    setCopied(false);

    if (initialFunctionName) {
      const target = sortedDocs.find(
        (d) => d.name.toUpperCase() === initialFunctionName.toUpperCase(),
      );
      if (target) {
        setSearch('');
        setCategory('All');
        setSelectedName(target.name);
        setMobileShowDetail(true);
        return;
      }
    }

    setMobileShowDetail(false);
    // Focus search input when opening generically from the toolbar
    const t = window.setTimeout(() => {
      searchInputRef.current?.focus();
    }, 30);
    return () => window.clearTimeout(t);
  }, [open, initialFunctionName, sortedDocs]);

  // Capture Escape so closing docs never cancels an active formula edit behind it
  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        onClose();
      }
    };
    document.addEventListener('keydown', onKeyDown, true);
    return () => document.removeEventListener('keydown', onKeyDown, true);
  }, [open, onClose]);

  const filteredDocs = useMemo(() => {
    const q = search.trim().toLowerCase();
    return sortedDocs.filter((fn) => {
      if (category !== 'All' && fn.category !== category) return false;
      if (!q) return true;
      if (fn.name.toLowerCase().includes(q)) return true;
      if (fn.category.toLowerCase().includes(q)) return true;
      if (fn.summary.toLowerCase().includes(q)) return true;
      if (fn.example.toLowerCase().includes(q)) return true;
      return fn.params.some(
        (p) => p.name.toLowerCase().includes(q) || p.desc.toLowerCase().includes(q),
      );
    });
  }, [sortedDocs, search, category]);

  const activeDoc: FormulaDoc | undefined = useMemo(() => {
    const found = filteredDocs.find((d) => d.name === selectedName);
    return found ?? filteredDocs[0];
  }, [filteredDocs, selectedName]);

  // Scroll selected function into view in the sidebar list
  useEffect(() => {
    if (!open || !activeDoc || !listRef.current) return;
    const btn = listRef.current.querySelector(
      `[data-doc-fn="${activeDoc.name}"]`,
    ) as HTMLElement | null;
    if (btn) {
      btn.scrollIntoView({ block: 'nearest' });
    }
  }, [open, activeDoc]);

  // Reset copy feedback when switching functions
  useEffect(() => {
    setCopied(false);
  }, [activeDoc?.name]);

  if (!open) return null;

  const handleCopyExample = async () => {
    if (!activeDoc) return;
    try {
      await navigator.clipboard.writeText(activeDoc.example);
      setCopied(true);
      window.setTimeout(() => setCopied(false), 1600);
    } catch {
      // Fallback ignored in restricted contexts
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 backdrop-blur-[2px] p-2 sm:p-4"
      onClick={onClose}
    >
      <div
        role="dialog"
        aria-modal="true"
        aria-labelledby="function-docs-title"
        className="flex h-[88vh] sm:h-[82vh] max-h-[760px] w-full max-w-4xl flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-2xl"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="flex items-center justify-between gap-3 border-b border-slate-200 bg-slate-50/70 px-4 py-3 shrink-0">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#0D6E52]">
              <BookOpen className="h-4 w-4" />
            </div>
            <div className="min-w-0">
              <h2 id="function-docs-title" className="text-sm font-semibold text-slate-900">
                Function reference
              </h2>
              <p className="text-[11px] text-slate-500 tabular-nums">
                {filteredDocs.length} of {FORMULA_DOCS.length} functions
              </p>
            </div>
          </div>

          <button
            type="button"
            onClick={onClose}
            className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-200 hover:text-slate-800 cursor-pointer"
            aria-label="Close function reference"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Search & Category Filters */}
        <div className="border-b border-slate-200 bg-white px-4 py-2.5 shrink-0 space-y-2">
          <div className="relative">
            <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
            <input
              ref={searchInputRef}
              type="text"
              value={search}
              onChange={(e) => {
                setSearch(e.target.value);
                setMobileShowDetail(false);
              }}
              placeholder="Search functions by name, description, or argument…"
              className="w-full rounded-lg border border-slate-200 bg-slate-50/70 py-1.5 pl-8 pr-8 text-base sm:text-xs text-slate-900 placeholder:text-slate-400 outline-none focus:border-[#0D6E52] focus:bg-white focus:ring-2 focus:ring-[#0D6E52]/15"
            />
            {search && (
              <button
                type="button"
                onClick={() => setSearch('')}
                className="absolute right-2 top-1/2 -translate-y-1/2 rounded p-0.5 text-slate-400 hover:bg-slate-200/70 hover:text-slate-700 cursor-pointer"
                aria-label="Clear search"
              >
                <X className="h-3.5 w-3.5" />
              </button>
            )}
          </div>

          <div className="flex items-center gap-1.5 overflow-x-auto pb-0.5 grid-scroll">
            {CATEGORIES.map((cat) => {
              const active = category === cat;
              return (
                <button
                  key={cat}
                  type="button"
                  onClick={() => {
                    setCategory(cat);
                    setMobileShowDetail(false);
                  }}
                  className={`shrink-0 rounded-md px-2.5 py-1 text-[11px] font-medium transition-colors cursor-pointer ${
                    active
                      ? 'bg-[#D1FAE5] text-[#065F46]'
                      : 'bg-slate-100 text-slate-600 hover:bg-slate-200/80 hover:text-slate-900'
                  }`}
                >
                  {cat}
                </button>
              );
            })}
          </div>
        </div>

        {/* Body Split Pane */}
        <div className="flex flex-1 min-h-0 overflow-hidden">
          {/* Function List Sidebar */}
          <div
            ref={listRef}
            className={`${
              mobileShowDetail ? 'hidden sm:block' : 'block'
            } w-full sm:w-64 shrink-0 overflow-y-auto border-r border-slate-200 bg-slate-50/40 p-1.5 grid-scroll`}
          >
            {filteredDocs.length === 0 ? (
              <div className="px-3 py-8 text-center text-xs text-slate-500">
                No functions match “{search}”.
              </div>
            ) : (
              <ul className="space-y-0.5">
                {filteredDocs.map((fn) => {
                  const isActive = activeDoc?.name === fn.name;
                  return (
                    <li key={fn.name}>
                      <button
                        type="button"
                        data-doc-fn={fn.name}
                        onClick={() => {
                          setSelectedName(fn.name);
                          setMobileShowDetail(true);
                        }}
                        className={`flex w-full items-center justify-between gap-2 rounded-lg px-2.5 py-2 sm:py-1.5 text-left transition-colors cursor-pointer ${
                          isActive
                            ? 'bg-[#ECFDF5] text-[#065F46]'
                            : 'text-slate-700 hover:bg-slate-100'
                        }`}
                      >
                        <div className="min-w-0">
                          <div
                            className={`font-mono text-xs truncate ${
                              isActive ? 'font-semibold text-[#065F46]' : 'font-medium text-slate-900'
                            }`}
                          >
                            {fn.name}
                          </div>
                          <div className="text-[10px] text-slate-500 truncate">{fn.summary}</div>
                        </div>
                        <span
                          className={`shrink-0 text-[10px] ${
                            isActive ? 'text-[#0D6E52]' : 'text-slate-400'
                          }`}
                        >
                          {fn.category === 'Dynamic Array' ? 'Array' : fn.category}
                        </span>
                      </button>
                    </li>
                  );
                })}
              </ul>
            )}
          </div>

          {/* Selected Function Details */}
          <div
            className={`${
              mobileShowDetail ? 'block' : 'hidden sm:block'
            } flex-1 overflow-y-auto bg-white p-4 sm:p-6 grid-scroll`}
          >
            {!activeDoc ? (
              <div className="flex h-full items-center justify-center text-xs text-slate-400">
                Select a function to view its documentation.
              </div>
            ) : (
              <div className="space-y-5 max-w-2xl">
                {/* Mobile back link */}
                <button
                  type="button"
                  onClick={() => setMobileShowDetail(false)}
                  className="sm:hidden inline-flex items-center gap-1 rounded-md border border-slate-200 px-2.5 py-1 text-xs font-medium text-slate-600 hover:bg-slate-50 cursor-pointer"
                >
                  ← Back to list
                </button>

                {/* Title & Summary */}
                <div>
                  <div className="flex flex-wrap items-center gap-2">
                    <h3 className="font-mono text-xl font-bold text-slate-900">
                      {activeDoc.name}
                    </h3>
                    <span className="rounded-md bg-slate-100 px-2 py-0.5 text-[11px] font-medium text-slate-600">
                      {activeDoc.category}
                    </span>
                  </div>
                  <p className="mt-2 text-sm leading-relaxed text-slate-600">
                    {activeDoc.summary}
                  </p>
                </div>

                {/* Syntax */}
                <section>
                  <h4 className="mb-1.5 text-[11px] font-semibold uppercase tracking-wider text-slate-400">
                    Syntax
                  </h4>
                  <div className="rounded-lg border border-slate-200 bg-slate-50 px-3.5 py-2.5 font-mono text-xs sm:text-[13px] text-slate-800 break-words leading-relaxed">
                    <span className="font-semibold text-[#065F46]">{activeDoc.name}</span>
                    <span className="text-slate-400">(</span>
                    {activeDoc.params.length === 0 ? (
                      <span className="text-slate-400 italic">no arguments</span>
                    ) : (
                      activeDoc.params.map((p, idx) => (
                        <React.Fragment key={p.name}>
                          {idx > 0 && <span className="text-slate-400">, </span>}
                          <span className={p.optional ? 'text-slate-500' : 'text-slate-900 font-medium'}>
                            {formatParamSignature(p)}
                          </span>
                        </React.Fragment>
                      ))
                    )}
                    <span className="text-slate-400">)</span>
                  </div>
                </section>

                {/* Arguments */}
                <section>
                  <h4 className="mb-2 text-[11px] font-semibold uppercase tracking-wider text-slate-400">
                    Arguments
                  </h4>
                  {activeDoc.params.length === 0 ? (
                    <p className="text-xs text-slate-500">
                      This function takes no arguments.
                    </p>
                  ) : (
                    <div className="divide-y divide-slate-100 rounded-lg border border-slate-200">
                      {activeDoc.params.map((param, idx) => (
                        <div
                          key={param.name}
                          className="flex flex-col sm:flex-row sm:items-baseline gap-1 sm:gap-3 px-3.5 py-2.5 text-xs"
                        >
                          <div className="flex items-baseline gap-2 sm:w-44 shrink-0">
                            <span className="w-4 font-mono text-[10px] text-slate-400 tabular-nums shrink-0">
                              {idx + 1}.
                            </span>
                            <span className="font-mono font-semibold text-slate-900 break-words">
                              {param.name}
                            </span>
                          </div>
                          <div className="flex-1 pl-6 sm:pl-0">
                            <p className="text-slate-600 leading-relaxed">{param.desc}</p>
                            <div className="mt-1 flex items-center gap-2 text-[10px]">
                              <span
                                className={
                                  param.optional
                                    ? 'font-medium text-slate-400'
                                    : 'font-semibold text-[#0D6E52]'
                                }
                              >
                                {param.optional ? 'Optional' : 'Required'}
                              </span>
                              {param.repeatable && (
                                <span className="text-slate-400">· Repeatable</span>
                              )}
                            </div>
                          </div>
                        </div>
                      ))}
                    </div>
                  )}
                </section>

                {/* Example */}
                <section>
                  <h4 className="mb-1.5 text-[11px] font-semibold uppercase tracking-wider text-slate-400">
                    Example
                  </h4>
                  <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2 rounded-lg border border-emerald-200/80 bg-[#ECFDF5]/60 px-3.5 py-2.5">
                    <code className="font-mono text-xs sm:text-[13px] font-medium text-[#065F46] break-all">
                      {activeDoc.example}
                    </code>
                    <div className="flex items-center gap-1.5 shrink-0">
                      <button
                        type="button"
                        onClick={() => void handleCopyExample()}
                        className="inline-flex items-center gap-1.5 rounded-md border border-slate-200 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] transition-colors cursor-pointer"
                      >
                        {copied ? (
                          <>
                            <Check className="h-3 w-3 text-[#0D6E52]" />
                            Copied
                          </>
                        ) : (
                          <>
                            <Copy className="h-3 w-3" />
                            Copy
                          </>
                        )}
                      </button>
                      {!isEditing && onInsertExample && (
                        <button
                          type="button"
                          onClick={() => {
                            onInsertExample(activeDoc.example);
                            onClose();
                          }}
                          className="inline-flex items-center gap-1 rounded-md bg-[#0D6E52] px-2.5 py-1 text-[11px] font-medium text-white hover:bg-[#09533E] transition-colors cursor-pointer"
                        >
                          Insert
                        </button>
                      )}
                    </div>
                  </div>
                </section>
              </div>
            )}
          </div>
        </div>
      </div>
    </div>
  );
};
