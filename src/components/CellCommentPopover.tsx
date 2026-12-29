import {
  CheckCircle2,
  MessageSquare,
  Pencil,
  RotateCcw,
  Send,
  Trash2,
  X,
} from 'lucide-react';
import React, { useEffect, useLayoutEffect, useRef, useState } from 'react';
import {
  MAX_COMMENT_AUTHOR_LENGTH,
  MAX_COMMENT_TEXT_LENGTH,
  formatCommentFullDate,
  formatCommentTimestamp,
} from '../spreadsheet/commentUtils';
import type { CellCommentThread } from '../spreadsheet/types';

function computeAnchoredPosition(
  anchorRect: DOMRect,
  popW: number,
  popH: number,
): { top: number; left: number } {
  const margin = 10;
  const vw = window.innerWidth;
  const vh = window.innerHeight;

  let left = anchorRect.right + 8;
  if (left + popW > vw - margin) {
    left = anchorRect.left - popW - 8;
  }
  if (left < margin) {
    left = Math.max(margin, Math.min(vw - popW - margin, anchorRect.left));
  }

  let top = anchorRect.top - 4;
  if (top + popH > vh - margin) {
    top = Math.max(margin, vh - popH - margin);
  }
  if (top < margin) {
    top = margin;
  }

  return { top, left };
}

export interface CommentHoverCardProps {
  cellLabel: string;
  thread: CellCommentThread;
  anchorRect: DOMRect;
  onPointerEnter: () => void;
  onPointerLeave: () => void;
  onOpenThread: () => void;
  onToggleResolve: () => void;
}

export const CommentHoverCard: React.FC<CommentHoverCardProps> = ({
  cellLabel,
  thread,
  anchorRect,
  onPointerEnter,
  onPointerLeave,
  onOpenThread,
  onToggleResolve,
}) => {
  const cardRef = useRef<HTMLDivElement>(null);
  const [pos, setPos] = useState<{ top: number; left: number }>(() =>
    computeAnchoredPosition(anchorRect, 290, 180),
  );

  useLayoutEffect(() => {
    const el = cardRef.current;
    const w = el?.offsetWidth || 290;
    const h = el?.offsetHeight || 160;
    setPos(computeAnchoredPosition(anchorRect, w, h));
  }, [anchorRect, thread]);

  const first = thread.messages[0];
  const latestReply = thread.messages.length > 1 ? thread.messages[thread.messages.length - 1] : null;
  const replyCount = Math.max(0, thread.messages.length - 1);

  return (
    <div
      ref={cardRef}
      role="tooltip"
      onMouseEnter={onPointerEnter}
      onMouseLeave={onPointerLeave}
      style={{ top: pos.top, left: pos.left }}
      className="fixed z-50 w-[290px] max-w-[calc(100vw-20px)] rounded-xl border border-slate-200 bg-white p-3 shadow-xl text-xs text-slate-800 dark:border-slate-700 dark:bg-[#0f172a] dark:text-slate-100"
    >
      <div className="flex items-center justify-between gap-2 pb-2 border-b border-slate-100 dark:border-slate-800">
        <div className="flex items-center gap-1.5 min-w-0 text-[11px] text-slate-500 dark:text-slate-400">
          <span className="font-mono font-semibold text-slate-900 dark:text-slate-100 tabular-nums">
            {cellLabel}
          </span>
          <span aria-hidden="true">·</span>
          <span
            className={
              thread.resolved
                ? 'font-medium text-slate-500 dark:text-slate-400'
                : 'font-medium text-[#065F46] dark:text-emerald-400'
            }
          >
            {thread.resolved ? 'Resolved' : 'Open'}
          </span>
          {replyCount > 0 && (
            <>
              <span aria-hidden="true">·</span>
              <span className="tabular-nums">
                {replyCount} {replyCount === 1 ? 'reply' : 'replies'}
              </span>
            </>
          )}
        </div>
      </div>

      {first && (
        <div className="pt-2 space-y-1">
          <div className="flex items-center gap-1.5 text-[11px] text-slate-500 dark:text-slate-400">
            {first.author && (
              <>
                <span className="font-semibold text-slate-700 dark:text-slate-200 truncate">
                  {first.author}
                </span>
                <span aria-hidden="true">·</span>
              </>
            )}
            <span className="tabular-nums shrink-0">{formatCommentTimestamp(first.createdAt)}</span>
          </div>
          <p className="text-xs leading-relaxed text-slate-800 dark:text-slate-200 whitespace-pre-wrap break-words line-clamp-4">
            {first.text}
          </p>
        </div>
      )}

      {latestReply && (
        <div className="mt-2 pt-2 border-t border-slate-100 dark:border-slate-800 space-y-0.5">
          <div className="flex items-center gap-1.5 text-[10px] text-slate-500 dark:text-slate-400">
            <span className="font-medium text-slate-600 dark:text-slate-300 truncate">
              {latestReply.author ? `Latest from ${latestReply.author}` : 'Latest reply'}
            </span>
            <span aria-hidden="true">·</span>
            <span className="tabular-nums shrink-0">
              {formatCommentTimestamp(latestReply.createdAt)}
            </span>
          </div>
          <p className="text-[11px] text-slate-600 dark:text-slate-300 whitespace-pre-wrap break-words line-clamp-2">
            {latestReply.text}
          </p>
        </div>
      )}

      <div className="mt-2.5 pt-2 border-t border-slate-100 dark:border-slate-800 flex items-center justify-between gap-2">
        <button
          type="button"
          onClick={onOpenThread}
          className="inline-flex items-center gap-1 rounded-md bg-[#0D6E52] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#0A5842] whitespace-nowrap shrink-0 cursor-pointer"
        >
          <MessageSquare className="h-3 w-3" />
          {replyCount > 0 ? 'View thread' : 'Reply'}
        </button>
        <button
          type="button"
          onClick={onToggleResolve}
          className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#065F46] dark:border-slate-700 dark:bg-[#1e293b] dark:text-slate-200 dark:hover:border-emerald-500 whitespace-nowrap shrink-0 cursor-pointer"
        >
          {thread.resolved ? (
            <>
              <RotateCcw className="h-3 w-3" />
              Reopen
            </>
          ) : (
            <>
              <CheckCircle2 className="h-3 w-3" />
              Resolve
            </>
          )}
        </button>
      </div>
    </div>
  );
};

export interface CellCommentPopoverProps {
  cellLabel: string;
  sheetName: string;
  thread: CellCommentThread | null;
  anchorRect: DOMRect;
  defaultAuthor: string;
  onChangeDefaultAuthor: (name: string) => void;
  onPost: (text: string, author: string) => void;
  onEditMessage: (messageId: string, text: string) => void;
  onDeleteMessage: (messageId: string) => void;
  onToggleResolve: () => void;
  onDeleteThread: () => void;
  onClose: () => void;
}

export const CellCommentPopover: React.FC<CellCommentPopoverProps> = ({
  cellLabel,
  sheetName,
  thread,
  anchorRect,
  defaultAuthor,
  onChangeDefaultAuthor,
  onPost,
  onEditMessage,
  onDeleteMessage,
  onToggleResolve,
  onDeleteThread,
  onClose,
}) => {
  const popRef = useRef<HTMLDivElement>(null);
  const textareaRef = useRef<HTMLTextAreaElement>(null);
  const [draft, setDraft] = useState('');
  const [authorDraft, setAuthorDraft] = useState(defaultAuthor);
  const [editingMsgId, setEditingMsgId] = useState<string | null>(null);
  const [editingText, setEditingText] = useState('');
  const [confirmDelete, setConfirmDelete] = useState(false);

  const [pos, setPos] = useState<{ top: number; left: number }>(() =>
    computeAnchoredPosition(anchorRect, 340, 320),
  );

  useEffect(() => {
    setAuthorDraft(defaultAuthor);
  }, [defaultAuthor]);

  useEffect(() => {
    setDraft('');
    setEditingMsgId(null);
    setConfirmDelete(false);
    const id = window.setTimeout(() => textareaRef.current?.focus(), 20);
    return () => window.clearTimeout(id);
  }, [cellLabel, sheetName]);

  useLayoutEffect(() => {
    const el = popRef.current;
    const w = el?.offsetWidth || 340;
    const h = el?.offsetHeight || 280;
    setPos(computeAnchoredPosition(anchorRect, w, h));
  }, [anchorRect, thread, editingMsgId, confirmDelete]);

  useEffect(() => {
    const onDocMouseDown = (e: MouseEvent) => {
      if (popRef.current && !popRef.current.contains(e.target as Node)) {
        onClose();
      }
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation();
        if (editingMsgId) {
          setEditingMsgId(null);
        } else if (confirmDelete) {
          setConfirmDelete(false);
        } else {
          onClose();
        }
      }
    };
    document.addEventListener('mousedown', onDocMouseDown);
    window.addEventListener('keydown', onKeyDown, true);
    return () => {
      document.removeEventListener('mousedown', onDocMouseDown);
      window.removeEventListener('keydown', onKeyDown, true);
    };
  }, [onClose, editingMsgId, confirmDelete]);

  const handleSubmit = () => {
    const text = draft.trim();
    if (!text) return;
    const cleanAuthor = authorDraft.trim().slice(0, MAX_COMMENT_AUTHOR_LENGTH);
    onChangeDefaultAuthor(cleanAuthor);
    onPost(text, cleanAuthor);
    setDraft('');
  };

  const handleSaveEdit = (messageId: string) => {
    const text = editingText.trim();
    if (!text) return;
    onEditMessage(messageId, text);
    setEditingMsgId(null);
    setEditingText('');
  };

  return (
    <div
      ref={popRef}
      role="dialog"
      aria-label={`Comments for ${cellLabel}`}
      style={{ top: pos.top, left: pos.left }}
      onMouseDown={(e) => e.stopPropagation()}
      className="fixed z-50 flex w-[340px] max-w-[calc(100vw-20px)] max-h-[min(480px,calc(100vh-24px))] flex-col rounded-xl border border-slate-200 bg-white shadow-2xl text-slate-800 dark:border-slate-700 dark:bg-[#0f172a] dark:text-slate-100"
    >
      {/* Header */}
      <div className="flex items-center justify-between gap-2 border-b border-slate-200 px-3.5 py-2.5 shrink-0 dark:border-slate-800">
        <div className="flex items-center gap-1.5 min-w-0 text-xs">
          <MessageSquare className="h-3.5 w-3.5 text-[#0D6E52] dark:text-emerald-400 shrink-0" />
          <span className="font-mono font-semibold text-slate-900 dark:text-slate-100 tabular-nums">
            {cellLabel}
          </span>
          <span aria-hidden="true" className="text-slate-300 dark:text-slate-600">
            ·
          </span>
          <span className="truncate text-[11px] text-slate-500 dark:text-slate-400">
            {sheetName}
          </span>
          {thread && (
            <>
              <span aria-hidden="true" className="text-slate-300 dark:text-slate-600">
                ·
              </span>
              <span
                className={`text-[11px] font-medium shrink-0 ${
                  thread.resolved
                    ? 'text-slate-500 dark:text-slate-400'
                    : 'text-[#065F46] dark:text-emerald-400'
                }`}
              >
                {thread.resolved ? 'Resolved' : 'Open'}
              </span>
            </>
          )}
        </div>

        <div className="flex items-center gap-1 shrink-0">
          {thread && (
            <>
              <button
                type="button"
                onClick={onToggleResolve}
                title={thread.resolved ? 'Reopen thread' : 'Resolve thread'}
                aria-label={thread.resolved ? 'Reopen thread' : 'Resolve thread'}
                className="rounded-md p-1 text-slate-500 hover:bg-[#ECFDF5] hover:text-[#065F46] dark:text-slate-400 dark:hover:bg-emerald-950/60 dark:hover:text-emerald-300 cursor-pointer"
              >
                {thread.resolved ? (
                  <RotateCcw className="h-3.5 w-3.5" />
                ) : (
                  <CheckCircle2 className="h-3.5 w-3.5" />
                )}
              </button>
              <button
                type="button"
                onClick={() => setConfirmDelete((v) => !v)}
                title="Delete comment thread"
                aria-label="Delete comment thread"
                className="rounded-md p-1 text-slate-400 hover:bg-red-50 hover:text-red-600 dark:text-slate-400 dark:hover:bg-red-950/50 dark:hover:text-red-400 cursor-pointer"
              >
                <Trash2 className="h-3.5 w-3.5" />
              </button>
            </>
          )}
          <button
            type="button"
            onClick={onClose}
            aria-label="Close comments"
            className="rounded-md p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700 dark:hover:bg-slate-800 dark:hover:text-slate-200 cursor-pointer"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
      </div>

      {/* Inline Delete Confirmation */}
      {confirmDelete && thread && (
        <div className="flex items-center justify-between gap-2 border-b border-red-200 bg-red-50 px-3.5 py-2 text-xs text-red-800 dark:border-red-900/60 dark:bg-red-950/40 dark:text-red-200">
          <span className="font-medium">Delete this thread?</span>
          <div className="flex items-center gap-1.5 shrink-0">
            <button
              type="button"
              onClick={() => setConfirmDelete(false)}
              className="rounded-md border border-slate-200 bg-white px-2 py-0.5 text-[11px] font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-[#1e293b] dark:text-slate-200 cursor-pointer whitespace-nowrap"
            >
              Cancel
            </button>
            <button
              type="button"
              onClick={() => {
                setConfirmDelete(false);
                onDeleteThread();
              }}
              className="rounded-md bg-red-600 px-2 py-0.5 text-[11px] font-semibold text-white hover:bg-red-700 cursor-pointer whitespace-nowrap"
            >
              Delete
            </button>
          </div>
        </div>
      )}

      {/* Existing Messages */}
      {thread && thread.messages.length > 0 && (
        <div className="flex-1 min-h-0 overflow-y-auto divide-y divide-slate-100 dark:divide-slate-800">
          {thread.messages.map((msg) => {
            const isEditingThis = editingMsgId === msg.id;
            return (
              <div key={msg.id} className="group px-3.5 py-2.5 space-y-1">
                <div className="flex items-center justify-between gap-2">
                  <div className="flex items-center gap-1.5 min-w-0 text-[11px] text-slate-500 dark:text-slate-400">
                    {msg.author && (
                      <>
                        <span className="font-semibold text-slate-800 dark:text-slate-200 truncate">
                          {msg.author}
                        </span>
                        <span aria-hidden="true">·</span>
                      </>
                    )}
                    <span
                      className="tabular-nums shrink-0"
                      title={formatCommentFullDate(msg.createdAt)}
                    >
                      {formatCommentTimestamp(msg.createdAt)}
                    </span>
                    {msg.updatedAt && (
                      <>
                        <span aria-hidden="true">·</span>
                        <span className="italic shrink-0">edited</span>
                      </>
                    )}
                  </div>
                  {!isEditingThis && (
                    <div className="flex items-center gap-0.5 opacity-0 group-hover:opacity-100 focus-within:opacity-100 transition-opacity shrink-0">
                      <button
                        type="button"
                        onClick={() => {
                          setEditingMsgId(msg.id);
                          setEditingText(msg.text);
                        }}
                        title="Edit message"
                        aria-label="Edit message"
                        className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700 dark:hover:bg-slate-800 dark:hover:text-slate-200 cursor-pointer"
                      >
                        <Pencil className="h-3 w-3" />
                      </button>
                      <button
                        type="button"
                        onClick={() => onDeleteMessage(msg.id)}
                        title={
                          thread.messages.length === 1
                            ? 'Delete comment thread'
                            : 'Delete reply'
                        }
                        aria-label="Delete message"
                        className="rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-600 dark:hover:bg-red-950/50 dark:hover:text-red-400 cursor-pointer"
                      >
                        <Trash2 className="h-3 w-3" />
                      </button>
                    </div>
                  )}
                </div>

                {isEditingThis ? (
                  <div className="space-y-1.5 pt-0.5">
                    <textarea
                      autoFocus
                      rows={3}
                      value={editingText}
                      maxLength={MAX_COMMENT_TEXT_LENGTH}
                      onChange={(e) => setEditingText(e.target.value)}
                      onKeyDown={(e) => {
                        if ((e.metaKey || e.ctrlKey) && e.key === 'Enter') {
                          e.preventDefault();
                          handleSaveEdit(msg.id);
                        }
                      }}
                      className="w-full resize-none rounded-lg border border-[#0D6E52] bg-white px-2.5 py-1.5 text-xs text-slate-900 focus:outline-none focus:ring-2 focus:ring-[#0D6E52]/20 dark:bg-[#1e293b] dark:text-slate-100"
                    />
                    <div className="flex items-center justify-end gap-1.5">
                      <button
                        type="button"
                        onClick={() => {
                          setEditingMsgId(null);
                          setEditingText('');
                        }}
                        className="rounded-md px-2.5 py-1 text-[11px] font-medium text-slate-600 hover:bg-slate-100 dark:text-slate-300 dark:hover:bg-slate-800 cursor-pointer whitespace-nowrap"
                      >
                        Cancel
                      </button>
                      <button
                        type="button"
                        disabled={!editingText.trim()}
                        onClick={() => handleSaveEdit(msg.id)}
                        className="rounded-md bg-[#0D6E52] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#0A5842] disabled:opacity-45 cursor-pointer whitespace-nowrap"
                      >
                        Save
                      </button>
                    </div>
                  </div>
                ) : (
                  <p className="text-xs leading-relaxed text-slate-800 dark:text-slate-200 whitespace-pre-wrap break-words">
                    {msg.text}
                  </p>
                )}
              </div>
            );
          })}
          {thread.resolved && (thread.resolvedAt || thread.resolvedBy) && (
            <div className="bg-slate-50 px-3.5 py-1.5 text-[11px] text-slate-500 dark:bg-[#0b1220] dark:text-slate-400">
              Resolved
              {thread.resolvedBy ? ` by ${thread.resolvedBy}` : ''}
              {thread.resolvedAt ? ` · ${formatCommentTimestamp(thread.resolvedAt)}` : ''}
            </div>
          )}
        </div>
      )}

      {/* Composer */}
      <div className="border-t border-slate-200 bg-slate-50/70 p-3 space-y-2 rounded-b-xl shrink-0 dark:border-slate-800 dark:bg-[#0b1220]">
        <input
          type="text"
          value={authorDraft}
          maxLength={MAX_COMMENT_AUTHOR_LENGTH}
          onChange={(e) => setAuthorDraft(e.target.value)}
          onBlur={() => onChangeDefaultAuthor(authorDraft.trim())}
          placeholder="Your name (optional)"
          aria-label="Your name (optional)"
          className="w-full rounded-md border border-slate-200 bg-white px-2.5 py-1 text-[11px] text-slate-800 placeholder:text-slate-400 focus:border-[#0D6E52] focus:outline-none dark:border-slate-700 dark:bg-[#1e293b] dark:text-slate-100 dark:placeholder:text-slate-500"
        />
        <textarea
          ref={textareaRef}
          rows={thread ? 2 : 3}
          value={draft}
          maxLength={MAX_COMMENT_TEXT_LENGTH}
          onChange={(e) => setDraft(e.target.value)}
          onKeyDown={(e) => {
            if ((e.metaKey || e.ctrlKey) && e.key === 'Enter') {
              e.preventDefault();
              handleSubmit();
            }
          }}
          placeholder={thread ? 'Add a reply…' : 'Add a comment…'}
          aria-label={thread ? 'Add a reply' : 'Add a comment'}
          className="w-full resize-none rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs text-slate-900 placeholder:text-slate-400 focus:border-[#0D6E52] focus:outline-none focus:ring-2 focus:ring-[#0D6E52]/20 dark:border-slate-700 dark:bg-[#1e293b] dark:text-slate-100 dark:placeholder:text-slate-500"
        />
        <div className="flex items-center justify-between gap-2">
          <span className="text-[10px] text-slate-400 dark:text-slate-500">
            Saved in workbook file · Ctrl/⌘+Enter
          </span>
          <button
            type="button"
            disabled={!draft.trim()}
            onClick={handleSubmit}
            className="inline-flex items-center gap-1 rounded-md bg-[#0D6E52] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[#0A5842] disabled:opacity-45 cursor-pointer whitespace-nowrap shrink-0"
          >
            <Send className="h-3 w-3" />
            {thread ? 'Reply' : 'Post'}
          </button>
        </div>
      </div>
    </div>
  );
};
