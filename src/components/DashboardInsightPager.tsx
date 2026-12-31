import {
  ArrowLeft,
  ArrowRight,
  ChevronLeft,
  ChevronRight,
  Copy,
  FileText,
  MoreHorizontal,
  Pencil,
  Plus,
  Trash2,
} from 'lucide-react';
import React, { useEffect, useRef, useState } from 'react';
import type { DashboardInsight } from '../spreadsheet/types';

interface DashboardInsightPagerProps {
  insights: DashboardInsight[];
  activeInsightId: string;
  readOnly?: boolean;
  onSelectInsight: (id: string) => void;
  onAddInsight: () => void;
  onRenameInsight: (id: string, nextName: string) => void;
  onReorderInsight: (fromIdx: number, toIdx: number) => void;
  onDuplicateInsight: (id: string) => void;
  onDeleteInsight: (id: string) => void;
}

const DRAG_INSIGHT_MIME = 'application/x-foliosheets-insight';

export const DashboardInsightPager: React.FC<DashboardInsightPagerProps> = ({
  insights,
  activeInsightId,
  readOnly = false,
  onSelectInsight,
  onAddInsight,
  onRenameInsight,
  onReorderInsight,
  onDuplicateInsight,
  onDeleteInsight,
}) => {
  const activeIdx = Math.max(
    0,
    insights.findIndex((ins) => ins.id === activeInsightId),
  );
  const canPrev = activeIdx > 0;
  const canNext = activeIdx < insights.length - 1;
  const canDelete = insights.length > 1;

  const [editingId, setEditingId] = useState<string | null>(null);
  const [nameDraft, setNameDraft] = useState('');
  const renameInputRef = useRef<HTMLInputElement>(null);
  const cancelledRenameRef = useRef(false);

  const [menuState, setMenuState] = useState<{
    id: string;
    idx: number;
    top: number;
    left: number;
    confirmDelete: boolean;
  } | null>(null);
  const menuRef = useRef<HTMLDivElement>(null);

  const [draggingIdx, setDraggingIdx] = useState<number | null>(null);
  const [dropTarget, setDropTarget] = useState<{ idx: number; side: 'left' | 'right' } | null>(
    null,
  );
  const tabRefs = useRef<Map<string, HTMLDivElement>>(new Map());
  const tabListRef = useRef<HTMLDivElement>(null);

  // Scroll the active tab into view when paging with Prev/Next or adding a new Insight
  useEffect(() => {
    const el = tabRefs.current.get(activeInsightId);
    el?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }, [activeInsightId, insights.length]);

  // Dismiss any open tab menu or rename input when switching active Insight or entering read-only mode
  useEffect(() => {
    setMenuState(null);
    if (readOnly) {
      setEditingId(null);
      setDraggingIdx(null);
      setDropTarget(null);
    }
  }, [activeInsightId, readOnly]);

  useEffect(() => {
    if (!editingId) return;
    requestAnimationFrame(() => {
      renameInputRef.current?.focus();
      renameInputRef.current?.select();
    });
  }, [editingId]);

  useEffect(() => {
    if (!menuState) return;
    const onDocDown = (e: MouseEvent) => {
      if (menuRef.current && !menuRef.current.contains(e.target as Node)) {
        setMenuState(null);
      }
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation();
        setMenuState(null);
      }
    };
    const onScrollOrResize = () => setMenuState(null);
    document.addEventListener('mousedown', onDocDown);
    document.addEventListener('keydown', onKeyDown, true);
    window.addEventListener('resize', onScrollOrResize);
    window.addEventListener('scroll', onScrollOrResize, true);
    return () => {
      document.removeEventListener('mousedown', onDocDown);
      document.removeEventListener('keydown', onKeyDown, true);
      window.removeEventListener('resize', onScrollOrResize);
      window.removeEventListener('scroll', onScrollOrResize, true);
    };
  }, [menuState]);

  const startRename = (ins: DashboardInsight) => {
    if (readOnly) return;
    cancelledRenameRef.current = false;
    setMenuState(null);
    setEditingId(ins.id);
    setNameDraft(ins.name);
  };

  const commitRename = (ins: DashboardInsight) => {
    if (cancelledRenameRef.current) {
      cancelledRenameRef.current = false;
      setEditingId(null);
      return;
    }
    const trimmed = nameDraft.trim();
    setEditingId(null);
    if (trimmed && trimmed !== ins.name) {
      onRenameInsight(ins.id, trimmed);
    }
  };

  const openMenu = (e: React.MouseEvent<HTMLButtonElement>, ins: DashboardInsight, idx: number) => {
    e.stopPropagation();
    if (readOnly) return;
    if (menuState?.id === ins.id) {
      setMenuState(null);
      return;
    }
    const rect = e.currentTarget.getBoundingClientRect();
    const menuWidth = 176;
    const estimatedHeight = 200;
    const left = Math.max(8, Math.min(rect.left, window.innerWidth - menuWidth - 8));
    const spaceBelow = window.innerHeight - rect.bottom - 8;
    const top =
      spaceBelow >= estimatedHeight || rect.top < estimatedHeight
        ? Math.min(rect.bottom + 4, Math.max(8, window.innerHeight - estimatedHeight - 8))
        : Math.max(8, rect.top - estimatedHeight - 4);
    setMenuState({
      id: ins.id,
      idx,
      top,
      left,
      confirmDelete: false,
    });
  };

  const handleTabDragStart = (e: React.DragEvent, idx: number) => {
    if (readOnly) {
      e.preventDefault();
      return;
    }
    setMenuState(null);
    setDraggingIdx(idx);
    e.dataTransfer.effectAllowed = 'move';
    e.dataTransfer.setData(DRAG_INSIGHT_MIME, String(idx));
    e.dataTransfer.setData('text/plain', `insight:${idx}`);
  };

  const handleTabDragOver = (e: React.DragEvent, idx: number) => {
    if (!e.dataTransfer.types.includes(DRAG_INSIGHT_MIME)) return;
    e.preventDefault();
    e.dataTransfer.dropEffect = 'move';
    const rect = e.currentTarget.getBoundingClientRect();
    const side: 'left' | 'right' = e.clientX < rect.left + rect.width / 2 ? 'left' : 'right';
    if (!dropTarget || dropTarget.idx !== idx || dropTarget.side !== side) {
      setDropTarget({ idx, side });
    }
  };

  const handleTabDragLeave = (e: React.DragEvent, idx: number) => {
    const related = e.relatedTarget as Node | null;
    if (related && e.currentTarget.contains(related)) return;
    if (dropTarget?.idx === idx) setDropTarget(null);
  };

  const handleTabDrop = (e: React.DragEvent, idx: number) => {
    if (!e.dataTransfer.types.includes(DRAG_INSIGHT_MIME)) return;
    e.preventDefault();
    const raw = e.dataTransfer.getData(DRAG_INSIGHT_MIME).trim();
    const fromIdx = raw === '' ? Number.NaN : Number(raw);
    const side = dropTarget?.idx === idx ? dropTarget.side : 'left';
    setDraggingIdx(null);
    setDropTarget(null);

    if (!Number.isInteger(fromIdx) || fromIdx < 0 || fromIdx >= insights.length) return;
    let targetIdx = side === 'right' ? idx + 1 : idx;
    if (fromIdx < targetIdx) targetIdx -= 1;
    if (targetIdx !== fromIdx) {
      onReorderInsight(fromIdx, targetIdx);
    }
  };

  const activeMenuInsight = menuState
    ? insights.find((ins) => ins.id === menuState.id) ?? null
    : null;

  return (
    <div className="flex items-center gap-2 border-b border-slate-200 bg-slate-50 px-3 py-1.5 shrink-0 min-w-0">
      {/* Prev / Counter / Next */}
      <div
        className="inline-flex h-7 items-center rounded-md border border-slate-200 bg-white overflow-hidden shrink-0"
        role="group"
        aria-label="Page through Insights"
      >
        <button
          type="button"
          disabled={!canPrev}
          onClick={() => canPrev && onSelectInsight(insights[activeIdx - 1].id)}
          className="inline-flex h-7 w-7 items-center justify-center text-slate-600 hover:bg-slate-50 hover:text-[#065F46] disabled:opacity-35 disabled:pointer-events-none cursor-pointer"
          title="Previous Insight"
          aria-label="Previous Insight"
        >
          <ChevronLeft className="h-3.5 w-3.5" />
        </button>
        <span
          className="inline-flex h-7 items-center px-2 text-[11px] font-medium text-slate-600 tabular-nums border-x border-slate-200 select-none whitespace-nowrap"
          aria-live="polite"
        >
          {activeIdx + 1} / {insights.length}
        </span>
        <button
          type="button"
          disabled={!canNext}
          onClick={() => canNext && onSelectInsight(insights[activeIdx + 1].id)}
          className="inline-flex h-7 w-7 items-center justify-center text-slate-600 hover:bg-slate-50 hover:text-[#065F46] disabled:opacity-35 disabled:pointer-events-none cursor-pointer"
          title="Next Insight"
          aria-label="Next Insight"
        >
          <ChevronRight className="h-3.5 w-3.5" />
        </button>
      </div>

      {/* Scrollable Insight Page Tabs */}
      <div
        ref={tabListRef}
        className="flex flex-1 min-w-0 items-center gap-1 overflow-x-auto no-scrollbar"
        role="tablist"
        aria-label="Dashboard Insights"
      >
        {insights.map((ins, idx) => {
          const isActive = ins.id === activeInsightId;
          const isEditing = editingId === ins.id;
          const isDragging = draggingIdx === idx;
          const isDropLeft =
            dropTarget?.idx === idx && dropTarget.side === 'left' && draggingIdx !== idx;
          const isDropRight =
            dropTarget?.idx === idx && dropTarget.side === 'right' && draggingIdx !== idx;

          return (
            <div
              key={ins.id}
              ref={(node) => {
                if (node) tabRefs.current.set(ins.id, node);
                else tabRefs.current.delete(ins.id);
              }}
              draggable={!readOnly && !isEditing}
              onDragStart={(e) => handleTabDragStart(e, idx)}
              onDragEnd={() => {
                setDraggingIdx(null);
                setDropTarget(null);
              }}
              onDragOver={(e) => {
                if (!readOnly) handleTabDragOver(e, idx);
              }}
              onDragLeave={(e) => {
                if (!readOnly) handleTabDragLeave(e, idx);
              }}
              onDrop={(e) => {
                if (!readOnly) handleTabDrop(e, idx);
              }}
              onClick={() => {
                if (!isEditing) onSelectInsight(ins.id);
              }}
              onDoubleClick={() => {
                if (!readOnly) startRename(ins);
              }}
              role="tab"
              aria-selected={isActive}
              tabIndex={0}
              onKeyDown={(e) => {
                if (isEditing || e.target !== e.currentTarget) return;
                if (e.key === 'Enter' || e.key === ' ') {
                  e.preventDefault();
                  onSelectInsight(ins.id);
                } else if (e.key === 'F2' && !readOnly) {
                  e.preventDefault();
                  startRename(ins);
                }
              }}
              title={
                readOnly
                  ? ins.name
                  : `${ins.name} (double-click to rename, drag to reorder)`
              }
              className={`group relative inline-flex h-7 max-w-[196px] shrink-0 items-center gap-1.5 rounded-md border px-2.5 text-xs transition-colors select-none ${
                isActive
                  ? 'border-[#0D6E52]/50 bg-white font-semibold text-[#065F46]'
                  : 'border-transparent bg-transparent font-medium text-slate-600 hover:bg-slate-200/70 hover:text-slate-900'
              } ${isDragging ? 'opacity-45' : ''} ${isEditing ? 'cursor-text' : 'cursor-pointer'}`}
            >
              {isDropLeft && (
                <span
                  aria-hidden="true"
                  className="pointer-events-none absolute -left-0.5 top-1 bottom-1 w-0.5 rounded-full bg-[#0D6E52] dark:bg-emerald-400"
                />
              )}
              {isDropRight && (
                <span
                  aria-hidden="true"
                  className="pointer-events-none absolute -right-0.5 top-1 bottom-1 w-0.5 rounded-full bg-[#0D6E52] dark:bg-emerald-400"
                />
              )}

              <FileText
                className={`h-3 w-3 shrink-0 ${
                  isActive ? 'text-[#0D6E52]' : 'text-slate-400 group-hover:text-slate-600'
                }`}
              />

              {isEditing ? (
                <input
                  ref={renameInputRef}
                  type="text"
                  value={nameDraft}
                  onChange={(e) => setNameDraft(e.target.value)}
                  onClick={(e) => e.stopPropagation()}
                  onBlur={() => commitRename(ins)}
                  onKeyDown={(e) => {
                    e.stopPropagation();
                    if (e.key === 'Enter') {
                      e.preventDefault();
                      commitRename(ins);
                    } else if (e.key === 'Escape') {
                      e.preventDefault();
                      cancelledRenameRef.current = true;
                      setEditingId(null);
                    }
                  }}
                  aria-label="Insight page name"
                  className="h-5 w-28 rounded border border-[#0D6E52] bg-white px-1 text-xs font-medium text-slate-900 outline-none"
                />
              ) : (
                <span className="truncate">{ins.name}</span>
              )}

              {!readOnly && !isEditing && (
                <button
                  type="button"
                  onClick={(e) => openMenu(e, ins, idx)}
                  aria-label={`Options for ${ins.name}`}
                  title="Insight options"
                  className={`inline-flex h-4 w-4 shrink-0 items-center justify-center rounded transition-opacity cursor-pointer ${
                    isActive || menuState?.id === ins.id
                      ? 'opacity-75 hover:opacity-100 hover:bg-slate-200/70'
                      : 'opacity-45 sm:opacity-0 sm:group-hover:opacity-80 focus:opacity-100 hover:bg-slate-200/70'
                  }`}
                >
                  <MoreHorizontal className="h-3 w-3" />
                </button>
              )}
            </div>
          );
        })}

        {/* Trailing + Insight button right next to the tabs */}
        {!readOnly && (
          <button
            type="button"
            onClick={onAddInsight}
            className="inline-flex h-7 shrink-0 items-center gap-1 rounded-md border border-dashed border-[#0D6E52]/50 bg-[#ECFDF5]/60 px-2.5 text-[11px] font-semibold text-[#065F46] hover:border-[#0D6E52] hover:bg-[#ECFDF5] cursor-pointer whitespace-nowrap ml-0.5"
            title="Add a new blank Insight page (2 Vertical)"
          >
            <Plus className="h-3 w-3" />
            <span>Insight</span>
          </button>
        )}
      </div>

      {/* Fixed-position context menu so horizontal tab scrolling never clips it */}
      {!readOnly && menuState && activeMenuInsight && (
        <div
          ref={menuRef}
          style={{ top: menuState.top, left: menuState.left }}
          className="fixed z-50 w-44 rounded-lg border border-slate-200 bg-white p-1 shadow-xl text-xs"
          role="menu"
          aria-label={`Actions for ${activeMenuInsight.name}`}
        >
          <button
            type="button"
            role="menuitem"
            onClick={() => startRename(activeMenuInsight)}
            className="flex w-full items-center gap-2 rounded-md px-2.5 py-1.5 text-left text-slate-700 hover:bg-slate-100 cursor-pointer"
          >
            <Pencil className="h-3.5 w-3.5 text-slate-400" />
            Rename
          </button>
          <button
            type="button"
            role="menuitem"
            disabled={menuState.idx <= 0}
            onClick={() => {
              onReorderInsight(menuState.idx, menuState.idx - 1);
              setMenuState(null);
            }}
            className="flex w-full items-center gap-2 rounded-md px-2.5 py-1.5 text-left text-slate-700 hover:bg-slate-100 disabled:opacity-40 disabled:pointer-events-none cursor-pointer"
          >
            <ArrowLeft className="h-3.5 w-3.5 text-slate-400" />
            Move left
          </button>
          <button
            type="button"
            role="menuitem"
            disabled={menuState.idx >= insights.length - 1}
            onClick={() => {
              onReorderInsight(menuState.idx, menuState.idx + 1);
              setMenuState(null);
            }}
            className="flex w-full items-center gap-2 rounded-md px-2.5 py-1.5 text-left text-slate-700 hover:bg-slate-100 disabled:opacity-40 disabled:pointer-events-none cursor-pointer"
          >
            <ArrowRight className="h-3.5 w-3.5 text-slate-400" />
            Move right
          </button>
          <button
            type="button"
            role="menuitem"
            onClick={() => {
              onDuplicateInsight(activeMenuInsight.id);
              setMenuState(null);
            }}
            className="flex w-full items-center gap-2 rounded-md px-2.5 py-1.5 text-left text-slate-700 hover:bg-slate-100 cursor-pointer"
          >
            <Copy className="h-3.5 w-3.5 text-slate-400" />
            Duplicate
          </button>

          <div className="my-1 border-t border-slate-100" />

          {menuState.confirmDelete ? (
            <div className="px-1.5 py-1 space-y-1.5">
              <p className="text-[11px] font-medium text-red-700 px-1">
                Delete &ldquo;{activeMenuInsight.name}&rdquo;?
              </p>
              <div className="flex items-center gap-1.5">
                <button
                  type="button"
                  onClick={() => {
                    onDeleteInsight(activeMenuInsight.id);
                    setMenuState(null);
                  }}
                  className="flex-1 rounded bg-red-600 px-2 py-1 text-[11px] font-semibold text-white hover:bg-red-700 cursor-pointer"
                >
                  Delete
                </button>
                <button
                  type="button"
                  onClick={() =>
                    setMenuState((prev) => (prev ? { ...prev, confirmDelete: false } : null))
                  }
                  className="flex-1 rounded border border-slate-200 bg-white px-2 py-1 text-[11px] font-medium text-slate-600 hover:bg-slate-50 cursor-pointer"
                >
                  Cancel
                </button>
              </div>
            </div>
          ) : (
            <button
              type="button"
              role="menuitem"
              disabled={!canDelete}
              onClick={() =>
                setMenuState((prev) => (prev ? { ...prev, confirmDelete: true } : null))
              }
              title={
                canDelete
                  ? 'Delete this Insight page'
                  : 'A dashboard must keep at least one Insight'
              }
              className="flex w-full items-center gap-2 rounded-md px-2.5 py-1.5 text-left text-red-600 hover:bg-red-50 disabled:opacity-40 disabled:pointer-events-none cursor-pointer"
            >
              <Trash2 className="h-3.5 w-3.5" />
              Delete
            </button>
          )}
        </div>
      )}
    </div>
  );
};
