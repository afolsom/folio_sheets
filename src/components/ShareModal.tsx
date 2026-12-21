import {
  AlertTriangle,
  Check,
  ChevronDown,
  ChevronRight,
  Copy,
  ExternalLink,
  Link2,
  Share2,
  X,
} from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import { formatRangeLabel } from '../spreadsheet/formulaEngine';
import {
  type BuiltShareLink,
  type ShareLinkFormat,
  type ShareLinkMode,
  type SnapshotScope,
  buildSnapshotShareUrl,
  buildWorkspaceShareUrl,
  formatByteSize,
} from '../spreadsheet/shareLink';
import type { OpenDocument, SelectionRange } from '../spreadsheet/types';

interface ShareModalProps {
  open: boolean;
  doc: OpenDocument | null;
  selection: SelectionRange;
  onClose: () => void;
  onToast: (message: string, tone?: 'ok' | 'err') => void;
  onOpenExportCsv: () => void;
}

export const ShareModal: React.FC<ShareModalProps> = ({
  open,
  doc,
  selection,
  onClose,
  onToast,
  onOpenExportCsv,
}) => {
  const [mode, setMode] = useState<ShareLinkMode>(() => (doc?.isPreview ? 'snapshot' : 'workspace'));
  const [snapshotScope, setSnapshotScope] = useState<SnapshotScope>('workbook');
  const [includeSheet, setIncludeSheet] = useState(true);
  const [includeRange, setIncludeRange] = useState(false);
  const [linkFormat, setLinkFormat] = useState<ShareLinkFormat>('https');
  const [built, setBuilt] = useState<BuiltShareLink | null>(null);
  const [isBuilding, setIsBuilding] = useState(false);
  const [buildError, setBuildError] = useState<string | null>(null);
  const [copied, setCopied] = useState(false);
  const [showTips, setShowTips] = useState(false);
  const urlInputRef = useRef<HTMLInputElement>(null);

  const activeSheet = useMemo(() => {
    if (!doc) return null;
    return (
      doc.workbook.sheets.find((s) => s.id === doc.workbook.activeSheetId) ??
      doc.workbook.sheets[0] ??
      null
    );
  }, [doc]);

  const rangeLabel = useMemo(() => formatRangeLabel(selection), [selection]);
  const hasMultiSheet = (doc?.workbook.sheets.length ?? 0) > 1;
  const canNativeShare = typeof navigator !== 'undefined' && typeof navigator.share === 'function';

  // Reset sensible defaults each time modal opens
  useEffect(() => {
    if (!open || !doc) return;
    setMode(doc.isPreview ? 'snapshot' : 'workspace');
    setSnapshotScope('workbook');
    setIncludeSheet(true);
    setIncludeRange(
      selection.start.row !== selection.end.row || selection.start.col !== selection.end.col,
    );
    setLinkFormat('https');
    setCopied(false);
    setBuildError(null);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [open, doc?.path, doc?.isPreview]);

  // Close on Escape
  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        onClose();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [open, onClose]);

  // Build URL live whenever options change
  useEffect(() => {
    if (!open || !doc || !activeSheet) return;
    let cancelled = false;
    setBuildError(null);

    const sheetParam = includeSheet ? activeSheet.name : undefined;
    const rangeParam = includeRange ? rangeLabel : undefined;

    if (mode === 'workspace') {
      const next = buildWorkspaceShareUrl({
        path: doc.path,
        sheet: sheetParam,
        range: rangeParam,
        format: linkFormat,
      });
      setBuilt(next);
      setIsBuilding(false);
      return;
    }

    setIsBuilding(true);
    void buildSnapshotShareUrl({
      name: doc.name,
      fileType: doc.fileType,
      workbook: doc.workbook,
      scope: hasMultiSheet ? snapshotScope : 'workbook',
      sheet: sheetParam,
      range: rangeParam,
      format: linkFormat,
    })
      .then((res) => {
        if (!cancelled) {
          setBuilt(res);
          setIsBuilding(false);
        }
      })
      .catch((err) => {
        if (!cancelled) {
          setBuilt(null);
          setBuildError(
            err instanceof Error ? err.message : 'Could not build snapshot link.',
          );
          setIsBuilding(false);
        }
      });

    return () => {
      cancelled = true;
    };
  }, [
    open,
    doc,
    activeSheet,
    mode,
    snapshotScope,
    includeSheet,
    includeRange,
    rangeLabel,
    linkFormat,
    hasMultiSheet,
  ]);

  if (!open || !doc || !activeSheet) return null;

  const handleCopy = async () => {
    if (!built?.url) return;
    try {
      await navigator.clipboard.writeText(built.url);
      setCopied(true);
      onToast('Share link copied');
      window.setTimeout(() => setCopied(false), 1800);
    } catch {
      urlInputRef.current?.focus();
      urlInputRef.current?.select();
      try {
        document.execCommand('copy');
        setCopied(true);
        onToast('Share link copied');
        window.setTimeout(() => setCopied(false), 1800);
      } catch {
        onToast('Select the link and copy it manually', 'err');
      }
    }
  };

  const handleNativeShare = async () => {
    if (!built?.url || !canNativeShare) return;
    try {
      await navigator.share({
        title: doc.name,
        text: `Open ${doc.name} in FolioSheets`,
        url: built.url,
      });
    } catch (err) {
      if (err instanceof Error && err.name === 'AbortError') return;
      onToast('Could not open share sheet', 'err');
    }
  };

  const sizeNote =
    built?.sizeLevel === 'large'
      ? 'Very large — share one tab, use a workspace link, or export a file'
      : built?.sizeLevel === 'caution'
        ? 'Long link — some chat apps may truncate it'
        : 'Safe for chat & email';

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 backdrop-blur-[2px] p-3 sm:p-4"
      onClick={onClose}
    >
      <div
        className="w-full max-w-lg max-h-[90dvh] overflow-y-auto rounded-xl border border-slate-200 bg-white p-5 shadow-xl"
        onClick={(e) => e.stopPropagation()}
        role="dialog"
        aria-modal="true"
        aria-labelledby="share-modal-title"
      >
        {/* Header */}
        <div className="flex items-start justify-between gap-3 mb-4">
          <div className="min-w-0">
            <h3 id="share-modal-title" className="text-base font-semibold text-slate-900">
              Share link
            </h3>
            <p className="mt-0.5 text-xs text-slate-500 truncate">
              {doc.name}
              {doc.isPreview ? ' · Shared preview' : ''}
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="inline-flex h-8 w-8 shrink-0 items-center justify-center rounded-lg text-slate-400 hover:bg-slate-100 hover:text-slate-700 cursor-pointer"
            aria-label="Close share dialog"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="space-y-4">
          {/* Link Type Segmented Control */}
          <div>
            <span className="block text-xs font-medium text-slate-700 mb-1.5">Link type</span>
            <div className="grid grid-cols-2 gap-1 rounded-lg bg-slate-100 p-1">
              <button
                type="button"
                disabled={Boolean(doc.isPreview)}
                onClick={() => setMode('workspace')}
                className={`min-h-[38px] sm:min-h-[34px] rounded-md px-3 text-xs font-medium whitespace-nowrap transition-colors ${
                  mode === 'workspace'
                    ? 'bg-white text-[#065F46] shadow-sm'
                    : 'text-slate-600 hover:text-slate-900'
                } ${doc.isPreview ? 'opacity-50 cursor-not-allowed' : 'cursor-pointer'}`}
              >
                Workspace link
              </button>
              <button
                type="button"
                onClick={() => setMode('snapshot')}
                className={`min-h-[38px] sm:min-h-[34px] rounded-md px-3 text-xs font-medium whitespace-nowrap transition-colors cursor-pointer ${
                  mode === 'snapshot'
                    ? 'bg-white text-[#065F46] shadow-sm'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Snapshot link
              </button>
            </div>
            <p className="mt-1.5 text-[11px] text-slate-500 leading-relaxed">
              {mode === 'workspace'
                ? 'Links to this file path in your browser workspace or connected folder. Use Snapshot link when sharing across devices (like desktop to Android).'
                : 'Embeds a compressed copy inside the link so anyone can preview and save it with no server or shared folder.'}
            </p>
          </div>

          {/* Snapshot Scope (only when multi-sheet workbook) */}
          {mode === 'snapshot' && hasMultiSheet && (
            <div className="pt-1 border-t border-slate-100">
              <span className="block text-xs font-medium text-slate-700 mb-1.5">
                Snapshot contents
              </span>
              <div className="grid grid-cols-2 gap-1 rounded-lg bg-slate-100 p-1">
                <button
                  type="button"
                  onClick={() => setSnapshotScope('workbook')}
                  className={`min-h-[36px] sm:min-h-[32px] rounded-md px-3 text-xs font-medium whitespace-nowrap transition-colors cursor-pointer ${
                    snapshotScope === 'workbook'
                      ? 'bg-white text-slate-900 shadow-sm'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Entire workbook ({doc.workbook.sheets.length})
                </button>
                <button
                  type="button"
                  onClick={() => setSnapshotScope('active-sheet')}
                  className={`min-h-[36px] sm:min-h-[32px] rounded-md px-3 text-xs font-medium whitespace-nowrap truncate transition-colors cursor-pointer ${
                    snapshotScope === 'active-sheet'
                      ? 'bg-white text-slate-900 shadow-sm'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Current sheet only
                </button>
              </div>
            </div>
          )}

          {/* Optional Target Location */}
          <div className="pt-1 border-t border-slate-100">
            <span className="block text-xs font-medium text-slate-700 mb-2">
              Open directly to
            </span>
            <div className="flex flex-col sm:flex-row sm:items-center gap-2.5 sm:gap-5">
              <label className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer min-h-[28px]">
                <input
                  type="checkbox"
                  checked={includeSheet}
                  onChange={(e) => setIncludeSheet(e.target.checked)}
                  className="h-4 w-4 rounded border-slate-300 text-[#0D6E52] accent-[#0D6E52]"
                />
                <span>
                  Sheet tab <span className="font-mono text-slate-500">{activeSheet.name}</span>
                </span>
              </label>
              <label className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer min-h-[28px]">
                <input
                  type="checkbox"
                  checked={includeRange}
                  onChange={(e) => setIncludeRange(e.target.checked)}
                  className="h-4 w-4 rounded border-slate-300 text-[#0D6E52] accent-[#0D6E52]"
                />
                <span>
                  Selection <span className="font-mono text-slate-500 tabular-nums">{rangeLabel}</span>
                </span>
              </label>
            </div>
          </div>

          {/* Launch Format Toggle */}
          <div className="pt-1 border-t border-slate-100">
            <span className="block text-xs font-medium text-slate-700 mb-1.5">Link format</span>
            <div className="grid grid-cols-2 gap-1 rounded-lg bg-slate-100 p-1">
              <button
                type="button"
                onClick={() => setLinkFormat('https')}
                className={`min-h-[36px] sm:min-h-[32px] rounded-md px-3 text-xs font-medium whitespace-nowrap transition-colors cursor-pointer ${
                  linkFormat === 'https'
                    ? 'bg-white text-slate-900 shadow-sm'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                HTTPS link
              </button>
              <button
                type="button"
                onClick={() => setLinkFormat('protocol')}
                className={`min-h-[36px] sm:min-h-[32px] rounded-md px-3 text-xs font-medium whitespace-nowrap transition-colors cursor-pointer ${
                  linkFormat === 'protocol'
                    ? 'bg-white text-slate-900 shadow-sm'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                web+foliosheets://
              </button>
            </div>
            <p className="mt-1.5 text-[11px] text-slate-500 leading-relaxed">
              {linkFormat === 'https'
                ? 'Opens in the installed FolioSheets app where supported, or in the browser anywhere else.'
                : 'Explicitly asks the operating system to launch the installed FolioSheets app. Requires FolioSheets to be installed locally.'}
            </p>
          </div>

          {/* Generated Link Output */}
          <div className="pt-2 border-t border-slate-100">
            <div className="flex items-center justify-between gap-2 mb-1.5">
              <label htmlFor="generated-share-url" className="text-xs font-medium text-slate-700">
                Generated link
              </label>
              {mode === 'snapshot' && built && !isBuilding && (
                <span
                  className={`text-[11px] font-mono tabular-nums ${
                    built.sizeLevel === 'large'
                      ? 'text-red-600 font-medium'
                      : built.sizeLevel === 'caution'
                        ? 'text-amber-700'
                        : 'text-slate-500'
                  }`}
                >
                  {formatByteSize(built.length)} · {sizeNote}
                </span>
              )}
            </div>

            {buildError ? (
              <div className="rounded-lg border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-700">
                {buildError}
              </div>
            ) : (
              <div className="flex items-center gap-2">
                <div className="relative flex-1 min-w-0">
                  <Link2 className="pointer-events-none absolute left-2.5 top-1/2 -translate-y-1/2 h-3.5 w-3.5 text-slate-400" />
                  <input
                    id="generated-share-url"
                    ref={urlInputRef}
                    readOnly
                    value={isBuilding ? 'Compressing snapshot…' : built?.url ?? ''}
                    onFocus={(e) => e.currentTarget.select()}
                    className="h-10 sm:h-9 w-full rounded-lg border border-slate-300 bg-slate-50 pl-8 pr-2.5 font-mono text-[13px] sm:text-xs text-slate-800 focus:border-[#0D6E52] focus:outline-none focus:ring-2 focus:ring-[#0D6E52]/20"
                  />
                </div>
                <button
                  type="button"
                  disabled={!built?.url || isBuilding}
                  onClick={() => void handleCopy()}
                  className="inline-flex h-10 sm:h-9 shrink-0 items-center gap-1.5 rounded-lg bg-[#0D6E52] px-3.5 text-xs font-semibold text-white hover:bg-[#0A5842] disabled:opacity-50 whitespace-nowrap cursor-pointer"
                >
                  {copied ? <Check className="h-3.5 w-3.5" /> : <Copy className="h-3.5 w-3.5" />}
                  <span>{copied ? 'Copied' : 'Copy link'}</span>
                </button>
              </div>
            )}

            {/* Large Snapshot Warning */}
            {mode === 'snapshot' && built?.sizeLevel === 'large' && !isBuilding && (
              <div className="mt-2.5 flex items-start gap-2 rounded-lg border border-red-200 bg-red-50/70 px-3 py-2 text-[11px] text-red-700 leading-relaxed">
                <AlertTriangle className="h-3.5 w-3.5 shrink-0 mt-0.5" />
                <div className="space-y-1">
                  <p>
                    This snapshot is over 30 KB and may fail to open in some browsers or messaging apps.
                  </p>
                  <div className="flex flex-wrap gap-3 font-medium">
                    {hasMultiSheet && snapshotScope !== 'active-sheet' && (
                      <button
                        type="button"
                        onClick={() => setSnapshotScope('active-sheet')}
                        className="underline hover:text-red-900 cursor-pointer"
                      >
                        Share current sheet only
                      </button>
                    )}
                    {!doc.isPreview && (
                      <button
                        type="button"
                        onClick={() => setMode('workspace')}
                        className="underline hover:text-red-900 cursor-pointer"
                      >
                        Switch to workspace link
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={() => {
                        onClose();
                        onOpenExportCsv();
                      }}
                      className="underline hover:text-red-900 cursor-pointer"
                    >
                      Export CSV instead
                    </button>
                  </div>
                </div>
              </div>
            )}

            {/* Secondary action row */}
            <div className="mt-2.5 flex items-center justify-between gap-2">
              <button
                type="button"
                onClick={() => setShowTips((v) => !v)}
                className="inline-flex items-center gap-1 text-[11px] font-medium text-slate-600 hover:text-slate-900 cursor-pointer py-1"
              >
                {showTips ? (
                  <ChevronDown className="h-3.5 w-3.5" />
                ) : (
                  <ChevronRight className="h-3.5 w-3.5" />
                )}
                Auto-open tips
              </button>
              <div className="flex items-center gap-2">
                {linkFormat === 'protocol' && built?.url && !isBuilding && (
                  <a
                    href={built.url}
                    className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2.5 py-1.5 text-[11px] font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52]"
                  >
                    <ExternalLink className="h-3 w-3" />
                    Test link
                  </a>
                )}
                {canNativeShare && linkFormat === 'https' && built?.url && !isBuilding && (
                  <button
                    type="button"
                    onClick={() => void handleNativeShare()}
                    className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2.5 py-1.5 text-[11px] font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] cursor-pointer"
                  >
                    <Share2 className="h-3 w-3" />
                    Share…
                  </button>
                )}
              </div>
            </div>

            {showTips && (
              <div className="mt-2 rounded-lg border border-slate-200 bg-slate-50 px-3 py-2.5 text-[11px] text-slate-600 space-y-1.5 leading-relaxed">
                <p>
                  <span className="font-semibold text-slate-800">Auto-open in desktop app:</span>{' '}
                  Install FolioSheets in Chrome or Edge, then allow “Open supported links” in the
                  app settings. Clicking HTTPS links will focus your existing FolioSheets window.
                </p>
                <p>
                  <span className="font-semibold text-slate-800">Protocol links:</span>{' '}
                  The first time you click a <span className="font-mono">web+foliosheets://</span>{' '}
                  link, your browser asks to confirm opening FolioSheets—check “Always allow” for
                  one-click launches.
                </p>
                <p>
                  <span className="font-semibold text-slate-800">GitHub Pages privacy:</span>{' '}
                  Snapshot data lives after <span className="font-mono">#share=</span>, which
                  browsers never send to GitHub servers. Safari does not support custom{' '}
                  <span className="font-mono">web+</span> protocols, so HTTPS is best for Safari
                  and iOS.
                </p>
              </div>
            )}
          </div>
        </div>
      </div>
    </div>
  );
};
