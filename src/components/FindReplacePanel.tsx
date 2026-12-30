import { ChevronDown, ChevronUp, List, X } from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  formatRangeRef,
  type FindMatchItem,
  type FindReplaceOptions,
  type FindReplaceScope,
  type FindReplaceTarget,
} from '../spreadsheet/findReplace';
import type { NormalizedRange } from '../spreadsheet/types';

export interface FindReplaceSheetOption {
  id: string;
  name: string;
}

interface FindReplacePanelProps {
  sheets: FindReplaceSheetOption[];
  activeSheetId: string;
  activeRange: NormalizedRange;
  focusReplace?: boolean;
  onClose: () => void;
  onComputeMatches: (options: FindReplaceOptions) => { matches: FindMatchItem[]; error?: string };
  onJumpToMatch: (match: FindMatchItem) => void;
  onReplaceOne: (
    match: FindMatchItem,
    options: FindReplaceOptions,
  ) => { replaced: boolean; skippedFormula: boolean; error?: string };
  onReplaceAll: (
    options: FindReplaceOptions,
  ) => { replacedCount: number; skippedFormulas: number; affectedSheets: number; error?: string };
}

const MAX_LIST_RESULTS = 200;

export const FindReplacePanel: React.FC<FindReplacePanelProps> = ({
  sheets,
  activeSheetId,
  activeRange,
  focusReplace = false,
  onClose,
  onComputeMatches,
  onJumpToMatch,
  onReplaceOne,
  onReplaceAll,
}) => {
  const isMultiCellSelection =
    activeRange.minRow !== activeRange.maxRow || activeRange.minCol !== activeRange.maxCol;

  const [query, setQuery] = useState('');
  const [replacement, setReplacement] = useState('');
  const [scope, setScope] = useState<FindReplaceScope>(
    isMultiCellSelection ? 'range' : 'current-sheet',
  );
  const [rangeSnapshot, setRangeSnapshot] = useState<NormalizedRange>(activeRange);
  const [rangeSheetId, setRangeSheetId] = useState<string>(activeSheetId);
  const [selectedSheetIds, setSelectedSheetIds] = useState<string[]>(() => [activeSheetId]);
  const [target, setTarget] = useState<FindReplaceTarget>('values');
  const [caseSensitive, setCaseSensitive] = useState(false);
  const [matchEntireCell, setMatchEntireCell] = useState(false);
  const [useRegex, setUseRegex] = useState(false);
  const [statusMessage, setStatusMessage] = useState('');
  const [activeMatchIdx, setActiveMatchIdx] = useState<number>(-1);
  const [showMatchList, setShowMatchList] = useState(false);

  const findInputRef = useRef<HTMLInputElement>(null);
  const replaceInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (focusReplace) {
      replaceInputRef.current?.focus();
      replaceInputRef.current?.select();
    } else {
      findInputRef.current?.focus();
      findInputRef.current?.select();
    }
  }, [focusReplace]);

  // Ensure selectedSheetIds stays valid if sheets list changes
  const validSelectedSheetIds = useMemo(() => {
    const valid = new Set(sheets.map((s) => s.id));
    const filtered = selectedSheetIds.filter((id) => valid.has(id));
    return filtered;
  }, [selectedSheetIds, sheets]);

  const options: FindReplaceOptions = useMemo(
    () => ({
      query,
      replacement,
      scope,
      target,
      caseSensitive,
      matchEntireCell,
      useRegex,
      range: rangeSnapshot,
      rangeSheetId,
      selectedSheetIds: validSelectedSheetIds,
    }),
    [
      query,
      replacement,
      scope,
      target,
      caseSensitive,
      matchEntireCell,
      useRegex,
      rangeSnapshot,
      rangeSheetId,
      validSelectedSheetIds,
    ],
  );

  const { matches, error } = useMemo(() => {
    if (!query) return { matches: [] as FindMatchItem[], error: undefined };
    return onComputeMatches(options);
  }, [onComputeMatches, options, query]);

  // Keep activeMatchIdx within bounds when query/options/results change
  useEffect(() => {
    if (matches.length === 0) {
      setActiveMatchIdx(-1);
    } else if (activeMatchIdx >= matches.length) {
      setActiveMatchIdx(0);
    }
  }, [matches.length, activeMatchIdx]);

  const stepMatch = (direction: 1 | -1) => {
    if (!query || error || matches.length === 0) {
      if (query && !error) setStatusMessage('No matching cells found');
      return;
    }
    const nextIdx =
      activeMatchIdx < 0
        ? direction === 1
          ? 0
          : matches.length - 1
        : (activeMatchIdx + direction + matches.length) % matches.length;
    setActiveMatchIdx(nextIdx);
    const m = matches[nextIdx];
    onJumpToMatch(m);
    const sheetPrefix = sheets.length > 1 ? `${m.sheetName}!` : '';
    setStatusMessage(`Match ${nextIdx + 1} of ${matches.length} (${sheetPrefix}${m.address})`);
  };

  const handleReplaceCurrent = () => {
    if (!query || error) return;
    if (matches.length === 0) {
      setStatusMessage('No matching cells found');
      return;
    }
    const idx = activeMatchIdx >= 0 && activeMatchIdx < matches.length ? activeMatchIdx : 0;
    const current = matches[idx];
    const res = onReplaceOne(current, options);
    if (res.error) {
      setStatusMessage(res.error);
      return;
    }
    if (res.skippedFormula) {
      setStatusMessage(
        `Skipped formula at ${current.address} (switch "Look in" to Formulas or Both to edit)`,
      );
      if (matches.length > 1) {
        const nextIdx = (idx + 1) % matches.length;
        setActiveMatchIdx(nextIdx);
        onJumpToMatch(matches[nextIdx]);
      }
      return;
    }
    if (!res.replaced) {
      setStatusMessage(`No text replaced in ${current.address}`);
      return;
    }
    const remaining = Math.max(0, matches.length - 1);
    setStatusMessage(
      remaining > 0
        ? `Replaced ${current.address} (${remaining} match${remaining === 1 ? '' : 'es'} left)`
        : `Replaced ${current.address} — no more matches`,
    );
    // Keep pointer at same index so it advances naturally to the next remaining match
    const nextIdx = remaining > 0 ? idx % remaining : -1;
    setActiveMatchIdx(nextIdx);
    if (remaining > 0) {
      onJumpToMatch(matches[(idx + 1) % matches.length]);
    }
  };

  const handleReplaceAllClick = () => {
    if (!query || error) return;
    const res = onReplaceAll(options);
    if (res.error) {
      setStatusMessage(res.error);
      return;
    }
    if (res.replacedCount === 0) {
      setStatusMessage(
        res.skippedFormulas > 0
          ? `No matches replaced (skipped ${res.skippedFormulas} formula cell${res.skippedFormulas === 1 ? '' : 's'})`
          : 'No matches replaced',
      );
      return;
    }
    const parts = [
      `Replaced ${res.replacedCount} cell${res.replacedCount === 1 ? '' : 's'}`,
    ];
    if (res.affectedSheets > 1) {
      parts.push(`across ${res.affectedSheets} sheets`);
    }
    if (res.skippedFormulas > 0) {
      parts.push(
        `(skipped ${res.skippedFormulas} formula${res.skippedFormulas === 1 ? '' : 's'})`,
      );
    }
    setStatusMessage(parts.join(' '));
    setActiveMatchIdx(-1);
  };

  const toggleSheetSelection = (sheetId: string) => {
    setSelectedSheetIds((prev) =>
      prev.includes(sheetId) ? prev.filter((id) => id !== sheetId) : [...prev, sheetId],
    );
    setActiveMatchIdx(-1);
  };

  const scopeButtonClass = (id: FindReplaceScope) =>
    `flex-1 rounded-md px-2 py-1.5 text-[11px] font-medium transition-colors cursor-pointer whitespace-nowrap ${
      scope === id
        ? 'bg-[#0D6E52] text-white shadow-xs'
        : 'text-slate-600 hover:bg-white hover:text-slate-900'
    }`;

  const targetButtonClass = (id: FindReplaceTarget) =>
    `flex-1 rounded-md px-2 py-1.5 text-[11px] font-medium transition-colors cursor-pointer whitespace-nowrap ${
      target === id
        ? 'bg-[#0D6E52] text-white shadow-xs'
        : 'text-slate-600 hover:bg-white hover:text-slate-900'
    }`;

  const rangeLabel = formatRangeRef(rangeSnapshot);
  const rangeOwnerName = sheets.find((s) => s.id === rangeSheetId)?.name;

  return (
    <div>
      <div className="flex items-center justify-between mb-3.5">
        <div className="flex items-baseline gap-2">
          <h3 className="text-base font-semibold text-slate-900">Find and replace</h3>
          <span className="hidden sm:inline text-[11px] text-slate-400">
            Enter next · Shift+Enter prev
          </span>
        </div>
        <button
          type="button"
          onClick={onClose}
          aria-label="Close find and replace"
          className="p-1 rounded hover:bg-slate-100 text-slate-400 cursor-pointer"
        >
          <X className="h-4 w-4" />
        </button>
      </div>

      <div className="space-y-3">
        {/* Find input */}
        <div>
          <div className="flex items-center justify-between mb-1">
            <label className="text-xs font-medium text-slate-600">Find</label>
            {query && !error && (
              <span className="text-[11px] font-medium tabular-nums text-slate-500">
                {matches.length === 0
                  ? '0 matches'
                  : activeMatchIdx >= 0
                    ? `${activeMatchIdx + 1} of ${matches.length}`
                    : `${matches.length} match${matches.length === 1 ? '' : 'es'}`}
              </span>
            )}
          </div>
          <input
            ref={findInputRef}
            type="text"
            autoComplete="off"
            value={query}
            onChange={(e) => {
              setQuery(e.target.value);
              setActiveMatchIdx(-1);
              setStatusMessage('');
            }}
            onKeyDown={(e) => {
              if (e.key === 'Enter' && query) {
                e.preventDefault();
                stepMatch(e.shiftKey ? -1 : 1);
              }
            }}
            className={`w-full rounded-lg border px-3 py-2 text-sm focus:outline-none ${
              error
                ? 'border-red-400 focus:border-red-500'
                : 'border-slate-300 focus:border-[#0D6E52]'
            }`}
            placeholder={useRegex ? 'Regular expression pattern...' : 'Text or value...'}
          />
          {error && <p className="mt-1 text-[11px] text-red-600">{error}</p>}
        </div>

        {/* Replace input */}
        <div>
          <label className="block text-xs font-medium text-slate-600 mb-1">Replace with</label>
          <input
            ref={replaceInputRef}
            type="text"
            autoComplete="off"
            value={replacement}
            onChange={(e) => setReplacement(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter' && query) {
                e.preventDefault();
                handleReplaceCurrent();
              }
            }}
            className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm focus:border-[#0D6E52] focus:outline-none"
            placeholder={
              useRegex ? 'Replacement (supports $1, $2 groups)...' : 'Replacement text...'
            }
          />
        </div>

        {/* Search scope */}
        <div>
          <div className="flex items-center justify-between mb-1">
            <label className="text-xs font-medium text-slate-600">Search in</label>
            {scope === 'range' && (
              <div className="flex items-center gap-2 text-[11px] text-slate-500">
                <span className="font-mono">
                  {sheets.length > 1 && rangeOwnerName ? `${rangeOwnerName}!` : ''}
                  {rangeLabel}
                </span>
                {(rangeSheetId !== activeSheetId ||
                  activeRange.minRow !== rangeSnapshot.minRow ||
                  activeRange.maxRow !== rangeSnapshot.maxRow ||
                  activeRange.minCol !== rangeSnapshot.minCol ||
                  activeRange.maxCol !== rangeSnapshot.maxCol) && (
                  <button
                    type="button"
                    onClick={() => {
                      setRangeSnapshot(activeRange);
                      setRangeSheetId(activeSheetId);
                      setActiveMatchIdx(-1);
                    }}
                    className="text-[#0D6E52] hover:underline font-medium cursor-pointer"
                  >
                    Use selection
                  </button>
                )}
              </div>
            )}
          </div>
          <div className="flex gap-1 rounded-lg bg-slate-100 p-1">
            <button
              type="button"
              onClick={() => {
                setScope('range');
                setActiveMatchIdx(-1);
              }}
              className={scopeButtonClass('range')}
            >
              Selected range
            </button>
            <button
              type="button"
              onClick={() => {
                setScope('current-sheet');
                setActiveMatchIdx(-1);
              }}
              className={scopeButtonClass('current-sheet')}
            >
              This sheet
            </button>
            <button
              type="button"
              onClick={() => {
                setScope('selected-sheets');
                setActiveMatchIdx(-1);
              }}
              className={scopeButtonClass('selected-sheets')}
            >
              Selected sheets
            </button>
            <button
              type="button"
              onClick={() => {
                setScope('workbook');
                setActiveMatchIdx(-1);
              }}
              className={scopeButtonClass('workbook')}
            >
              Workbook
            </button>
          </div>

          {scope === 'selected-sheets' && (
            <div className="mt-2 rounded-lg border border-slate-200 bg-slate-50 p-2.5">
              <div className="flex items-center justify-between mb-1.5">
                <span className="text-[11px] font-medium text-slate-600">
                  Choose sheets ({validSelectedSheetIds.length}/{sheets.length})
                </span>
                <div className="flex items-center gap-2 text-[11px]">
                  <button
                    type="button"
                    onClick={() => {
                      setSelectedSheetIds(sheets.map((s) => s.id));
                      setActiveMatchIdx(-1);
                    }}
                    className="text-[#0D6E52] hover:underline cursor-pointer"
                  >
                    All
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      setSelectedSheetIds([]);
                      setActiveMatchIdx(-1);
                    }}
                    className="text-slate-500 hover:underline cursor-pointer"
                  >
                    None
                  </button>
                </div>
              </div>
              <div className="flex flex-wrap gap-1.5 max-h-24 overflow-y-auto">
                {sheets.map((s) => {
                  const checked = validSelectedSheetIds.includes(s.id);
                  return (
                    <label
                      key={s.id}
                      className={`inline-flex items-center gap-1.5 rounded-md border px-2 py-1 text-[11px] cursor-pointer select-none ${
                        checked
                          ? 'border-[#0D6E52] bg-emerald-50 text-[#0D6E52] font-medium'
                          : 'border-slate-200 bg-white text-slate-600 hover:border-slate-300'
                      }`}
                    >
                      <input
                        type="checkbox"
                        checked={checked}
                        onChange={() => toggleSheetSelection(s.id)}
                        className="accent-[#0D6E52] h-3 w-3"
                      />
                      <span className="truncate max-w-[140px]">{s.name}</span>
                    </label>
                  );
                })}
              </div>
            </div>
          )}
        </div>

        {/* Look in (Values vs Formulas vs Both) */}
        <div>
          <label className="block text-xs font-medium text-slate-600 mb-1">Look in</label>
          <div className="flex gap-1 rounded-lg bg-slate-100 p-1">
            <button
              type="button"
              onClick={() => {
                setTarget('values');
                setActiveMatchIdx(-1);
              }}
              className={targetButtonClass('values')}
            >
              Values only
            </button>
            <button
              type="button"
              onClick={() => {
                setTarget('formulas');
                setActiveMatchIdx(-1);
              }}
              className={targetButtonClass('formulas')}
            >
              Formulas only
            </button>
            <button
              type="button"
              onClick={() => {
                setTarget('both');
                setActiveMatchIdx(-1);
              }}
              className={targetButtonClass('both')}
            >
              Values &amp; formulas
            </button>
          </div>
          <p className="mt-1 text-[11px] text-slate-500">
            {target === 'values'
              ? 'Finds displayed values; replace skips formula cells so formulas stay intact.'
              : target === 'formulas'
                ? 'Matches and replaces text strictly inside formula cells (=...).'
                : 'Matches values and formulas; replace updates raw cell text and formulas.'}
          </p>
        </div>

        {/* Matching options */}
        <div className="flex flex-wrap items-center gap-x-4 gap-y-2 pt-0.5">
          <label className="inline-flex items-center gap-1.5 text-xs text-slate-700 cursor-pointer select-none">
            <input
              type="checkbox"
              checked={caseSensitive}
              onChange={(e) => {
                setCaseSensitive(e.target.checked);
                setActiveMatchIdx(-1);
              }}
              className="accent-[#0D6E52] h-3.5 w-3.5 rounded"
            />
            Match case
          </label>
          <label className="inline-flex items-center gap-1.5 text-xs text-slate-700 cursor-pointer select-none">
            <input
              type="checkbox"
              checked={matchEntireCell}
              onChange={(e) => {
                setMatchEntireCell(e.target.checked);
                setActiveMatchIdx(-1);
              }}
              className="accent-[#0D6E52] h-3.5 w-3.5 rounded"
            />
            Match entire cell
          </label>
          <label className="inline-flex items-center gap-1.5 text-xs text-slate-700 cursor-pointer select-none">
            <input
              type="checkbox"
              checked={useRegex}
              onChange={(e) => {
                setUseRegex(e.target.checked);
                setActiveMatchIdx(-1);
              }}
              className="accent-[#0D6E52] h-3.5 w-3.5 rounded"
            />
            Use regex
          </label>
        </div>

        {/* Match preview list */}
        {showMatchList && query && !error && (
          <div className="rounded-lg border border-slate-200 bg-slate-50 overflow-hidden">
            {matches.length === 0 ? (
              <div className="px-3 py-2.5 text-xs text-slate-500">No matching cells found.</div>
            ) : (
              <div className="max-h-40 overflow-y-auto divide-y divide-slate-200">
                {matches.slice(0, MAX_LIST_RESULTS).map((m, idx) => (
                  <button
                    key={`${m.sheetId}:${m.address}`}
                    type="button"
                    onClick={() => {
                      setActiveMatchIdx(idx);
                      onJumpToMatch(m);
                      setStatusMessage(
                        `Match ${idx + 1} of ${matches.length} (${m.sheetName}!${m.address})`,
                      );
                    }}
                    className={`w-full flex items-center gap-2 px-2.5 py-1.5 text-left text-xs transition-colors cursor-pointer ${
                      idx === activeMatchIdx ? 'bg-emerald-50' : 'hover:bg-white'
                    }`}
                  >
                    <span className="shrink-0 font-mono text-[11px] font-semibold text-[#0D6E52] min-w-[68px] truncate">
                      {sheets.length > 1 ? `${m.sheetName}!` : ''}
                      {m.address}
                    </span>
                    {m.isFormula && (
                      <span className="shrink-0 rounded bg-slate-200 px-1 py-0.5 text-[10px] font-mono text-slate-600">
                        fx
                      </span>
                    )}
                    <span className="truncate text-slate-600 font-mono text-[11px]">
                      {m.preview}
                    </span>
                  </button>
                ))}
                {matches.length > MAX_LIST_RESULTS && (
                  <div className="px-2.5 py-1.5 text-[11px] text-slate-500 bg-slate-100">
                    Showing first {MAX_LIST_RESULTS} of {matches.length} matches
                  </div>
                )}
              </div>
            )}
          </div>
        )}

        {statusMessage && <p className="text-xs font-medium text-slate-700">{statusMessage}</p>}
      </div>

      {/* Action buttons */}
      <div className="mt-5 flex flex-wrap items-center justify-between gap-2">
        <button
          type="button"
          disabled={!query || Boolean(error)}
          onClick={() => setShowMatchList((v) => !v)}
          className="inline-flex items-center gap-1 rounded-lg border border-slate-300 px-2.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 cursor-pointer"
        >
          <List className="h-3.5 w-3.5" />
          {showMatchList ? 'Hide list' : 'Find all'}
        </button>

        <div className="flex flex-wrap items-center gap-1.5">
          <button
            type="button"
            disabled={!query || Boolean(error) || matches.length === 0}
            onClick={() => stepMatch(-1)}
            title="Find previous (Shift+Enter)"
            aria-label="Find previous"
            className="inline-flex items-center justify-center rounded-lg border border-slate-300 px-2 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 cursor-pointer"
          >
            <ChevronUp className="h-3.5 w-3.5" />
          </button>
          <button
            type="button"
            disabled={!query || Boolean(error) || matches.length === 0}
            onClick={() => stepMatch(1)}
            title="Find next (Enter)"
            aria-label="Find next"
            className="inline-flex items-center justify-center rounded-lg border border-slate-300 px-2 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 cursor-pointer"
          >
            <ChevronDown className="h-3.5 w-3.5" />
          </button>
          <button
            type="button"
            disabled={!query || Boolean(error) || matches.length === 0}
            onClick={handleReplaceCurrent}
            className="rounded-lg border border-slate-300 px-3 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 cursor-pointer"
          >
            Replace
          </button>
          <button
            type="button"
            disabled={!query || Boolean(error)}
            onClick={handleReplaceAllClick}
            className="rounded-lg bg-[#0D6E52] px-3.5 py-2 text-xs font-semibold text-white hover:bg-[#0A5842] disabled:opacity-40 cursor-pointer"
          >
            Replace all
          </button>
        </div>
      </div>
    </div>
  );
};
