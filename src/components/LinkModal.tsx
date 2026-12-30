import { ExternalLink, Link2, Trash2, X } from 'lucide-react';
import React, { useEffect, useRef, useState } from 'react';
import { normalizeLinkInputUrl } from '../spreadsheet/linkUtils';

interface LinkModalProps {
  open: boolean;
  cellAddress: string;
  initialText: string;
  initialUrl: string;
  hasExistingLink: boolean;
  isFormulaLink?: boolean;
  onClose: () => void;
  onSave: (text: string, url: string) => void;
  onRemove: () => void;
}

export const LinkModal: React.FC<LinkModalProps> = ({
  open,
  cellAddress,
  initialText,
  initialUrl,
  hasExistingLink,
  isFormulaLink = false,
  onClose,
  onSave,
  onRemove,
}) => {
  const [text, setText] = useState(initialText);
  const [url, setUrl] = useState(initialUrl);
  const [error, setError] = useState('');
  const urlInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (!open) return;
    setText(initialText);
    setUrl(initialUrl);
    setError('');
    const t = window.setTimeout(() => {
      urlInputRef.current?.focus();
      urlInputRef.current?.select();
    }, 10);
    return () => window.clearTimeout(t);
  }, [open, initialText, initialUrl]);

  useEffect(() => {
    if (!open) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        onClose();
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [open, onClose]);

  if (!open) return null;

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const safeUrl = normalizeLinkInputUrl(url);
    if (!safeUrl) {
      setError('Enter a valid link (http, https, mailto, or tel).');
      return;
    }
    setError('');
    onSave(text.trim() || url.trim(), safeUrl);
  };

  const previewSafeUrl = url.trim() ? normalizeLinkInputUrl(url) : null;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 backdrop-blur-[2px] p-4"
      onClick={onClose}
    >
      <form
        onSubmit={handleSubmit}
        autoComplete="off"
        className="w-full max-w-md rounded-xl border border-slate-200 bg-white p-5 shadow-xl"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="flex items-center justify-between mb-4">
          <div className="flex items-center gap-2">
            <div className="flex h-7 w-7 items-center justify-center rounded-lg bg-sky-50 text-sky-700 border border-sky-200/80">
              <Link2 className="h-3.5 w-3.5" />
            </div>
            <div>
              <h3 className="text-sm font-semibold text-slate-900">
                {hasExistingLink ? 'Edit link' : 'Insert link'}
              </h3>
              <p className="text-[11px] font-mono text-slate-500">Cell {cellAddress}</p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close link editor"
            className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-600 cursor-pointer"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="space-y-3">
          <div>
            <label className="block text-xs font-medium text-slate-600 mb-1">
              Display text
            </label>
            <input
              type="text"
              value={text}
              onChange={(e) => setText(e.target.value)}
              placeholder="Optional label (defaults to URL)"
              className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm text-slate-900 focus:border-[#0D6E52] focus:outline-none"
            />
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-600 mb-1">
              Link URL
            </label>
            <input
              ref={urlInputRef}
              type="text"
              value={url}
              onChange={(e) => {
                setUrl(e.target.value);
                if (error) setError('');
              }}
              placeholder="https://example.com or mailto:name@example.com"
              className={`w-full rounded-lg border px-3 py-2 text-sm text-slate-900 focus:outline-none ${
                error
                  ? 'border-red-400 focus:border-red-500'
                  : 'border-slate-300 focus:border-[#0D6E52]'
              }`}
            />
            {error ? (
              <p className="mt-1 text-[11px] text-red-600">{error}</p>
            ) : previewSafeUrl ? (
              <a
                href={previewSafeUrl}
                target="_blank"
                rel="noopener noreferrer"
                className="mt-1.5 inline-flex max-w-full items-center gap-1 text-[11px] text-sky-700 hover:underline truncate"
              >
                <ExternalLink className="h-3 w-3 shrink-0" />
                <span className="truncate">{previewSafeUrl}</span>
              </a>
            ) : (
              <p className="mt-1 text-[11px] text-slate-500">
                Supports web addresses (https/http), email (mailto:), and phone (tel:).
              </p>
            )}
            {isFormulaLink && (
              <p className="mt-1.5 rounded-md bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-[11px] text-slate-600">
                Saving updates this cell from a <span className="font-mono">=HYPERLINK()</span> formula to a direct editable link.
              </p>
            )}
          </div>
        </div>

        <div className="mt-5 flex items-center justify-between gap-2">
          <div>
            {hasExistingLink && (
              <button
                type="button"
                onClick={onRemove}
                className="inline-flex items-center gap-1.5 rounded-lg border border-red-200 bg-white px-3 py-2 text-xs font-medium text-red-600 hover:bg-red-50 cursor-pointer"
              >
                <Trash2 className="h-3.5 w-3.5" />
                Remove
              </button>
            )}
          </div>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onClose}
              className="rounded-lg border border-slate-300 px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
            >
              Cancel
            </button>
            <button
              type="submit"
              className="rounded-lg bg-[#0D6E52] px-4 py-2 text-xs font-semibold text-white hover:bg-[#0A5842] cursor-pointer"
            >
              {hasExistingLink ? 'Save link' : 'Insert link'}
            </button>
          </div>
        </div>
      </form>
    </div>
  );
};
