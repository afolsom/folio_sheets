import {
  CheckCircle2,
  MessageSquare,
  MessageSquarePlus,
  RotateCcw,
  Search,
  X,
} from 'lucide-react';
import React, { useMemo, useState } from 'react';
import {
  MAX_COMMENT_AUTHOR_LENGTH,
  formatCommentTimestamp,
  getThreadLastActivityIso,
  parseCommentKey,
} from '../spreadsheet/commentUtils';
import type { CellCommentThread, WorkbookData } from '../spreadsheet/types';

type StatusFilter = 'open' | 'resolved' | 'all';
type ScopeFilter = 'sheet' | 'workbook';

export interface CommentsPanelProps {
  workbook: WorkbookData;
  activeSheetId: string;
  activeCellLabel: string;
  defaultAuthor: string;
  onChangeDefaultAuthor: (name: string) => void;
  onJumpToComment: (sheetId: string, row: number, col: number) => void;
  onAddCommentAtActiveCell: () => void;
  onToggleResolveComment: (sheetId: string, row: number, col: number) => void;
  onClose: () => void;
}

interface FlatCommentEntry {
  sheetId: string;
  sheetName: string;
  sheetOrder: number;
  cellKey: string;
  row: number;
  col: number;
  thread: CellCommentThread;
  lastActivityMs: number;
}

export const CommentsPanel: React.FC<CommentsPanelProps> = ({
  workbook,
  activeSheetId,
  activeCellLabel,
  defaultAuthor,
  onChangeDefaultAuthor,
  onJumpToComment,
  onAddCommentAtActiveCell,
  onToggleResolveComment,
  onClose,
}) => {
  const [statusFilter, setStatusFilter] = useState<StatusFilter>('open');
  const [scopeFilter, setScopeFilter] = useState<ScopeFilter>('sheet');
  const [search, setSearch] = useState('');

  const allEntries = useMemo<FlatCommentEntry[]>(() => {
    const list: FlatCommentEntry[] = [];
    workbook.sheets.forEach((s, sheetOrder) => {
      if (s.dashboard || !s.comments) return;
      for (const [key, thread] of Object.entries(s.comments)) {
        if (!thread || thread.messages.length === 0) continue;
        const coords = parseCommentKey(key);
        if (!coords) continue;
        const lastIso = getThreadLastActivityIso(thread);
        const lastMs = Date.parse(lastIso) || 0;
        list.push({
          sheetId: s.id,
          sheetName: s.name,
          sheetOrder,
          cellKey: key,
          row: coords.row,
          col: coords.col,
          thread,
          lastActivityMs: lastMs,
        });
      }
    });
    return list.sort(
      (a, b) =>
        a.sheetOrder - b.sheetOrder || a.row - b.row || a.col - b.col,
    );
  }, [workbook.sheets]);

  const scopedEntries = useMemo(
    () =>
      scopeFilter === 'sheet'
        ? allEntries.filter((e) => e.sheetId === activeSheetId)
        : allEntries,
    [allEntries, scopeFilter, activeSheetId],
  );

  const openCount = useMemo(
    () => scopedEntries.filter((e) => !e.thread.resolved).length,
    [scopedEntries],
  );
  const resolvedCount = useMemo(
    () => scopedEntries.filter((e) => e.thread.resolved).length,
    [scopedEntries],
  );

  const filteredEntries = useMemo(() => {
    const q = search.trim().toLowerCase();
    return scopedEntries.filter((e) => {
      if (statusFilter === 'open' && e.thread.resolved) return false;
      if (statusFilter === 'resolved' && !e.thread.resolved) return false;
      if (!q) return true;
      if (e.cellKey.toLowerCase().includes(q)) return true;
      if (e.sheetName.toLowerCase().includes(q)) return true;
      return e.thread.messages.some(
        (m) =>
          m.text.toLowerCase().includes(q) ||
          (m.author?.toLowerCase().includes(q) ?? false),
      );
    });
  }, [scopedEntries, statusFilter, search]);

  return (
    <aside
      aria-label="Comments panel"
      className="flex w-80 max-w-[90vw] shrink-0 flex-col border-l border-slate-200 bg-white min-h-0 overflow-hidden absolute inset-y-0 right-0 z-30 shadow-xl md:static md:shadow-none dark:border-slate-800 dark:bg-[#0f172a]"
    >
      {/* Header */}
      <div className="flex items-center justify-between gap-2 border-b border-slate-200 px-3.5 py-2.5 shrink-0 dark:border-slate-800">
        <div className="flex items-center gap-2 min-w-0">
          <MessageSquare className="h-4 w-4 text-[#0D6E52] dark:text-emerald-400 shrink-0" />
          <h2 className="text-sm font-semibold text-slate-900 dark:text-slate-100 truncate">
            Comments
          </h2>
          {openCount > 0 && (
            <span className="text-xs text-slate-500 dark:text-slate-400 tabular-nums shrink-0">
              {openCount} open
            </span>
          )}
        </div>
        <div className="flex items-center gap-1 shrink-0">
          <button
            type="button"
            onClick={onAddCommentAtActiveCell}
            className="inline-flex h-7 items-center gap-1 rounded-md bg-[#0D6E52] px-2.5 text-[11px] font-semibold text-white hover:bg-[#0A5842] cursor-pointer whitespace-nowrap"
            title={`Add or view comment on ${activeCellLabel}`}
          >
            <MessageSquarePlus className="h-3.5 w-3.5" />
            <span>{activeCellLabel}</span>
          </button>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close comments panel"
            className="rounded-md p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700 dark:hover:bg-slate-800 dark:hover:text-slate-200 cursor-pointer"
          >
            <X className="h-4 w-4" />
          </button>
        </div>
      </div>

      {/* Controls: Author, Scope, Status, Search */}
      <div className="border-b border-slate-200 p-3 space-y-2.5 shrink-0 dark:border-slate-800">
        <div className="flex items-center gap-2">
          <label
            htmlFor="comments-panel-author"
            className="text-[11px] font-medium text-slate-500 dark:text-slate-400 whitespace-nowrap shrink-0"
          >
            Your name
          </label>
          <input
            id="comments-panel-author"
            type="text"
            value={defaultAuthor}
            maxLength={MAX_COMMENT_AUTHOR_LENGTH}
            onChange={(e) => onChangeDefaultAuthor(e.target.value)}
            placeholder="Optional"
            className="min-w-0 flex-1 rounded-md border border-slate-200 bg-slate-50 px-2 py-1 text-[11px] text-slate-800 placeholder:text-slate-400 focus:border-[#0D6E52] focus:bg-white focus:outline-none dark:border-slate-700 dark:bg-[#1e293b] dark:text-slate-100 dark:placeholder:text-slate-500"
          />
        </div>

        <div className="flex items-center gap-2">
          <div
            role="group"
            aria-label="Comment status filter"
            className="flex flex-1 items-center rounded-lg bg-slate-100 p-0.5 dark:bg-[#1e293b]"
          >
            {(
              [
                { id: 'open', label: `Open (${openCount})` },
                { id: 'resolved', label: `Resolved (${resolvedCount})` },
                { id: 'all', label: 'All' },
              ] as const
            ).map((tab) => {
              const active = statusFilter === tab.id;
              return (
                <button
                  key={tab.id}
                  type="button"
                  onClick={() => setStatusFilter(tab.id)}
                  className={`flex-1 rounded-md px-1.5 py-1 text-[11px] font-medium transition-colors whitespace-nowrap cursor-pointer tabular-nums ${
                    active
                      ? 'bg-white text-slate-900 shadow-xs dark:bg-[#0f172a] dark:text-slate-100'
                      : 'text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-slate-100'
                  }`}
                >
                  {tab.label}
                </button>
              );
            })}
          </div>
        </div>

        <div className="flex items-center justify-between gap-2">
          <div
            role="group"
            aria-label="Comment scope"
            className="inline-flex items-center rounded-lg bg-slate-100 p-0.5 dark:bg-[#1e293b]"
          >
            <button
              type="button"
              onClick={() => setScopeFilter('sheet')}
              className={`rounded-md px-2 py-0.5 text-[11px] font-medium transition-colors whitespace-nowrap cursor-pointer ${
                scopeFilter === 'sheet'
                  ? 'bg-white text-slate-900 shadow-xs dark:bg-[#0f172a] dark:text-slate-100'
                  : 'text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-slate-100'
              }`}
            >
              This sheet
            </button>
            <button
              type="button"
              onClick={() => setScopeFilter('workbook')}
              className={`rounded-md px-2 py-0.5 text-[11px] font-medium transition-colors whitespace-nowrap cursor-pointer ${
                scopeFilter === 'workbook'
                  ? 'bg-white text-slate-900 shadow-xs dark:bg-[#0f172a] dark:text-slate-100'
                  : 'text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-slate-100'
              }`}
            >
              All sheets
            </button>
          </div>
          <span className="text-[10px] text-slate-400 dark:text-slate-500 tabular-nums">
            {filteredEntries.length} shown
          </span>
        </div>

        <div className="relative">
          <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
          <input
            type="text"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Search comments, authors, or cells…"
            aria-label="Search comments"
            className="w-full rounded-md border border-slate-200 bg-white pl-8 pr-7 py-1.5 text-xs text-slate-800 placeholder:text-slate-400 focus:border-[#0D6E52] focus:outline-none dark:border-slate-700 dark:bg-[#1e293b] dark:text-slate-100 dark:placeholder:text-slate-500"
          />
          {search && (
            <button
              type="button"
              onClick={() => setSearch('')}
              aria-label="Clear search"
              className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600 cursor-pointer"
            >
              <X className="h-3 w-3" />
            </button>
          )}
        </div>
      </div>

      {/* Thread List */}
      <div className="flex-1 min-h-0 overflow-y-auto divide-y divide-slate-100 dark:divide-slate-800">
        {filteredEntries.length === 0 ? (
          <div className="flex flex-col items-center justify-center px-5 py-12 text-center">
            <MessageSquare className="h-8 w-8 text-slate-300 dark:text-slate-600 mb-2.5" />
            <p className="text-xs font-semibold text-slate-700 dark:text-slate-200">
              {search.trim()
                ? 'No matching comments'
                : statusFilter === 'resolved'
                  ? 'No resolved comments'
                  : statusFilter === 'open'
                    ? 'No open comments'
                    : 'No comments yet'}
            </p>
            <p className="mt-1 text-[11px] leading-relaxed text-slate-500 dark:text-slate-400">
              Comments stay saved inside the workbook file when you share it with others.
            </p>
            {!search.trim() && statusFilter !== 'resolved' && (
              <button
                type="button"
                onClick={onAddCommentAtActiveCell}
                className="mt-4 inline-flex items-center gap-1.5 rounded-md border border-[#0D6E52] bg-[#ECFDF5] px-3 py-1.5 text-xs font-semibold text-[#065F46] hover:bg-[#D1FAE5] dark:border-emerald-600 dark:bg-emerald-950/50 dark:text-emerald-300 cursor-pointer whitespace-nowrap"
              >
                <MessageSquarePlus className="h-3.5 w-3.5" />
                Comment on {activeCellLabel}
              </button>
            )}
          </div>
        ) : (
          filteredEntries.map((entry) => {
            const first = entry.thread.messages[0];
            const replyCount = Math.max(0, entry.thread.messages.length - 1);
            const showSheet = scopeFilter === 'workbook' || entry.sheetId !== activeSheetId;
            return (
              <div
                key={`${entry.sheetId}:${entry.cellKey}`}
                onClick={() => onJumpToComment(entry.sheetId, entry.row, entry.col)}
                role="button"
                tabIndex={0}
                onKeyDown={(e) => {
                  if (e.key === 'Enter' || e.key === ' ') {
                    e.preventDefault();
                    onJumpToComment(entry.sheetId, entry.row, entry.col);
                  }
                }}
                className="group w-full px-3.5 py-3 text-left transition-colors hover:bg-slate-50 dark:hover:bg-[#1e293b]/70 cursor-pointer space-y-1 focus:outline-none focus-visible:bg-slate-50 dark:focus-visible:bg-[#1e293b]"
              >
                <div className="flex items-center justify-between gap-2">
                  <div className="flex items-center gap-1.5 min-w-0 text-[11px] text-slate-500 dark:text-slate-400">
                    <span className="font-mono font-semibold text-slate-900 dark:text-slate-100 tabular-nums shrink-0">
                      {showSheet ? `${entry.sheetName}!${entry.cellKey}` : entry.cellKey}
                    </span>
                    <span aria-hidden="true">·</span>
                    <span
                      className={`font-medium shrink-0 ${
                        entry.thread.resolved
                          ? 'text-slate-500 dark:text-slate-400'
                          : 'text-[#065F46] dark:text-emerald-400'
                      }`}
                    >
                      {entry.thread.resolved ? 'Resolved' : 'Open'}
                    </span>
                  </div>
                  <button
                    type="button"
                    onClick={(e) => {
                      e.stopPropagation();
                      onToggleResolveComment(entry.sheetId, entry.row, entry.col);
                    }}
                    title={entry.thread.resolved ? 'Reopen thread' : 'Resolve thread'}
                    aria-label={entry.thread.resolved ? 'Reopen thread' : 'Resolve thread'}
                    className="rounded p-1 text-slate-400 opacity-0 group-hover:opacity-100 focus-visible:opacity-100 hover:bg-[#ECFDF5] hover:text-[#065F46] dark:hover:bg-emerald-950/60 dark:hover:text-emerald-300 transition-opacity cursor-pointer shrink-0"
                  >
                    {entry.thread.resolved ? (
                      <RotateCcw className="h-3.5 w-3.5" />
                    ) : (
                      <CheckCircle2 className="h-3.5 w-3.5" />
                    )}
                  </button>
                </div>

                {first && (
                  <p className="text-xs leading-relaxed text-slate-700 dark:text-slate-200 whitespace-pre-wrap break-words line-clamp-3">
                    {first.text}
                  </p>
                )}

                <div className="flex items-center gap-1.5 text-[11px] text-slate-500 dark:text-slate-400">
                  {first?.author && (
                    <>
                      <span className="truncate font-medium text-slate-600 dark:text-slate-300">
                        {first.author}
                      </span>
                      <span aria-hidden="true">·</span>
                    </>
                  )}
                  <span className="tabular-nums shrink-0">
                    {formatCommentTimestamp(getThreadLastActivityIso(entry.thread))}
                  </span>
                  {replyCount > 0 && (
                    <>
                      <span aria-hidden="true">·</span>
                      <span className="tabular-nums shrink-0">
                        {replyCount} {replyCount === 1 ? 'reply' : 'replies'}
                      </span>
                    </>
                  )}
                </div>
              </div>
            );
          })
        )}
      </div>
    </aside>
  );
};
