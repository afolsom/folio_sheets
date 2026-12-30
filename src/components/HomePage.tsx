import {
  ArrowRight,
  BookOpen,
  ChevronRight,
  Code2,
  Database,
  ExternalLink,
  Folder,
  FolderPlus,
  HardDrive,
  LayoutDashboard,
  Mail,
  Moon,
  Sun,
  Table2,
  Trash2,
  TrendingUp,
} from 'lucide-react';
import React, { Suspense, lazy, useMemo, useRef, useState } from 'react';
import {
  CHANGELOG_CATEGORIES,
  CHANGELOG_ENTRIES,
  type ChangelogCategory,
} from '../data/changelog';
import type { StorageBackend } from '../spreadsheet/types';
import {
  MAX_SAVED_ROOT_FOLDERS,
  type SavedRootFolder,
  supportsLocalFolderAccess,
} from '../storage/fileSystem';
import { usePWAInstall } from '../hooks/usePWAInstall';
import { PWAInstallButton } from './PWAInstallButton';

const DocsBrowser = lazy(() =>
  import('./FunctionDocsModal').then((m) => ({ default: m.DocsBrowser })),
);

interface HomePageProps {
  backend: StorageBackend;
  savedRoots: SavedRootFolder[];
  activeRootId: string | null;
  pendingReconnectName: string | null;
  activeDocName: string | null;
  darkMode: boolean;
  onToggleDarkMode: () => void;
  onOpenBrowserWorkspace: () => Promise<void>;
  onResumeWorkspace: () => void;
  onConnectLocalFolder: () => Promise<boolean>;
  onSelectSavedRoot: (folder: SavedRootFolder) => Promise<boolean>;
  onRemoveSavedRoot: (folder: SavedRootFolder) => Promise<void>;
  onReconnectPending: () => Promise<void>;
}

function formatLastUsed(timestamp: number): string {
  if (!Number.isFinite(timestamp) || timestamp <= 0) return 'Saved';
  const now = new Date();
  const date = new Date(timestamp);
  const startOfToday = new Date(now.getFullYear(), now.getMonth(), now.getDate()).getTime();
  const startOfDate = new Date(date.getFullYear(), date.getMonth(), date.getDate()).getTime();
  const diffDays = Math.round((startOfToday - startOfDate) / 86_400_000);
  if (diffDays === 0) return 'Today';
  if (diffDays === 1) return 'Yesterday';
  if (diffDays > 1 && diffDays < 7) return `${diffDays} days ago`;
  return date.toLocaleDateString(undefined, { month: 'short', day: 'numeric' });
}

const CAPABILITIES = [
  {
    icon: Table2,
    title: 'Tables, Metrics & Formatting',
    description:
      'Form-based entry, calculated fields, reusable metrics with row-level filtering, dropdowns, named ranges, and conditional formatting.',
  },
  {
    icon: TrendingUp,
    title: 'Pivot Tables & Calculated Charts',
    description:
      'Cross-tab summaries that shift cleanly with row and column edits, copy & paste, and Table-mode charts powered by the same formula engine.',
  },
  {
    icon: LayoutDashboard,
    title: 'Dashboards & Presentation Mode',
    description:
      'Multi-page insight layouts with charts, inline pivots, KPI cards, and live ranges—present full screen as slides or export to PDF and images.',
  },
  {
    icon: Database,
    title: 'Offline SQLite & .sql IDE',
    description:
      'Edit SQLite databases, inspect relationships, write and run .sql files in a full offline IDE, and sync workbooks to local folders.',
  },
];

export const HomePage: React.FC<HomePageProps> = ({
  backend,
  savedRoots,
  activeRootId,
  pendingReconnectName,
  activeDocName,
  darkMode,
  onToggleDarkMode,
  onOpenBrowserWorkspace,
  onResumeWorkspace,
  onConnectLocalFolder,
  onSelectSavedRoot,
  onRemoveSavedRoot,
  onReconnectPending,
}) => {
  const scrollRef = useRef<HTMLDivElement>(null);
  const [changelogFilter, setChangelogFilter] = useState<ChangelogCategory>('All');
  const [busyRootId, setBusyRootId] = useState<string | null>(null);
  const [confirmRemoveId, setConfirmRemoveId] = useState<string | null>(null);
  const [connecting, setConnecting] = useState(false);

  const localSupported = useMemo(() => supportsLocalFolderAccess(), []);
  const { isInstalled } = usePWAInstall();
  const sortedRoots = useMemo(
    () => [...savedRoots].sort((a, b) => b.lastUsedAt - a.lastUsedAt),
    [savedRoots],
  );
  const filteredChangelog = useMemo(() => {
    if (changelogFilter === 'All') return CHANGELOG_ENTRIES;
    return CHANGELOG_ENTRIES.filter((entry) => entry.category === changelogFilter);
  }, [changelogFilter]);

  const scrollToSection = (id: string) => {
    const container = scrollRef.current;
    const target = document.getElementById(id);
    if (!container || !target) return;
    target.scrollIntoView({ behavior: 'smooth', block: 'start' });
  };

  const handleConnectClick = async () => {
    if (connecting) return;
    setConnecting(true);
    try {
      await onConnectLocalFolder();
    } finally {
      setConnecting(false);
    }
  };

  const handleSelectRootClick = async (folder: SavedRootFolder) => {
    if (busyRootId) return;
    setConfirmRemoveId(null);
    setBusyRootId(folder.id);
    try {
      await onSelectSavedRoot(folder);
    } finally {
      setBusyRootId(null);
    }
  };

  const handleRemoveRootClick = async (folder: SavedRootFolder) => {
    if (busyRootId) return;
    setBusyRootId(folder.id);
    try {
      await onRemoveSavedRoot(folder);
      setConfirmRemoveId(null);
    } finally {
      setBusyRootId(null);
    }
  };

  const handleBrowserClick = async () => {
    if (busyRootId) return;
    setBusyRootId('browser');
    try {
      await onOpenBrowserWorkspace();
    } finally {
      setBusyRootId(null);
    }
  };

  return (
    <div
      ref={scrollRef}
      className="h-full w-full overflow-y-auto scroll-smooth bg-[#F8FAFC] dark:bg-[#0B1220] text-slate-900 dark:text-slate-100"
    >
      {/* Top Bar Contract: Brand — Concise nav links — Primary action */}
      <header className="sticky top-0 z-30 border-b border-slate-200 dark:border-slate-800 bg-white/95 dark:bg-slate-900/95 backdrop-blur-sm">
        <div className="mx-auto flex h-14 max-w-6xl items-center justify-between gap-6 px-4 sm:px-6">
          <button
            type="button"
            onClick={() => scrollRef.current?.scrollTo({ top: 0, behavior: 'smooth' })}
            className="flex items-center gap-2.5 whitespace-nowrap shrink-0 cursor-pointer focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-[#0D6E52] rounded-md"
          >
            <img
              src="./icon.svg"
              alt=""
              width={24}
              height={24}
              className="h-6 w-6 shrink-0 rounded-md"
            />
            <span className="text-base font-bold tracking-tight text-slate-900 dark:text-slate-100">
              FolioSheets
            </span>
          </button>

          <nav
            aria-label="Home sections"
            className="hidden md:flex items-center gap-6 text-sm font-medium text-slate-600 dark:text-slate-400"
          >
            <button
              type="button"
              onClick={() => scrollToSection('workspaces')}
              className="hover:text-slate-900 dark:hover:text-slate-100 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              Workspaces
            </button>
            <button
              type="button"
              onClick={() => scrollToSection('overview')}
              className="hover:text-slate-900 dark:hover:text-slate-100 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              Overview
            </button>
            <button
              type="button"
              onClick={() => scrollToSection('docs')}
              className="hover:text-slate-900 dark:hover:text-slate-100 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              Documentation
            </button>
            <button
              type="button"
              onClick={() => scrollToSection('changelog')}
              className="hover:text-slate-900 dark:hover:text-slate-100 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              Changelog
            </button>
          </nav>

          <div className="flex items-center gap-2.5 shrink-0">
            <button
              type="button"
              onClick={onToggleDarkMode}
              className="inline-flex h-9 w-9 items-center justify-center rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-700 dark:text-slate-200 hover:border-[#0D6E52] hover:text-[#0D6E52] transition-colors shrink-0 cursor-pointer"
              title={darkMode ? 'Switch to light mode' : 'Switch to dark mode'}
              aria-label={darkMode ? 'Switch to light mode' : 'Switch to dark mode'}
              aria-pressed={darkMode}
            >
              {darkMode ? <Sun className="h-4 w-4" /> : <Moon className="h-4 w-4" />}
            </button>
            <button
              type="button"
              onClick={onResumeWorkspace}
              className="inline-flex h-9 items-center gap-1.5 rounded-lg bg-[#0D6E52] px-4 text-xs font-semibold text-white hover:bg-[#0A5842] transition-colors whitespace-nowrap shrink-0 cursor-pointer focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-[#0D6E52] focus-visible:ring-offset-2"
            >
              <span>Open Workspace</span>
              <ArrowRight className="h-3.5 w-3.5" />
            </button>
          </div>
        </div>
      </header>

      <main className="mx-auto max-w-6xl px-4 sm:px-6 pb-16">
        {/* Hero & Root Folder Launcher */}
        <section
          id="workspaces"
          className="grid grid-cols-1 lg:grid-cols-12 gap-8 lg:gap-10 items-start pt-10 pb-12 sm:pt-14 sm:pb-16 scroll-mt-14"
        >
          {/* Left: Product Description & Primary Actions */}
          <div className="lg:col-span-6 xl:col-span-7 space-y-6">
            <p className="text-xs font-semibold tracking-wide text-[#0D6E52] dark:text-emerald-400">
              Offline-first spreadsheet workspace
            </p>

            <h1
              className="text-3xl sm:text-4xl lg:text-[2.75rem] font-bold tracking-tight text-slate-900 dark:text-slate-100 leading-[1.12] max-w-2xl"
              style={{ textWrap: 'balance' }}
            >
              Spreadsheets, tables, SQLite, and dashboards—locally.
            </h1>

            <p className="text-[15px] sm:text-base leading-relaxed text-slate-600 dark:text-slate-400 max-w-[60ch]">
              FolioSheets is a local-first workbook app built for structured data entry,
              reusable table metrics with row-level filtering, conditional formatting, pivot
              tables, Table-mode charts, full-screen presentation dashboards, and an offline
              SQLite explorer with a built-in .sql IDE. Everything runs privately in your
              browser with no account required, and you can connect local folders on your
              computer for direct file sync.
            </p>

            <div className="flex flex-wrap items-center gap-3 pt-1">
              <button
                type="button"
                onClick={handleConnectClick}
                disabled={connecting}
                className="inline-flex h-10 items-center gap-2 rounded-lg bg-[#0D6E52] px-5 text-sm font-semibold text-white hover:bg-[#0A5842] disabled:opacity-60 transition-colors whitespace-nowrap shrink-0 cursor-pointer focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-[#0D6E52] focus-visible:ring-offset-2"
              >
                <FolderPlus className="h-4 w-4" />
                <span>{connecting ? 'Connecting…' : 'Connect local folder'}</span>
              </button>

              <button
                type="button"
                onClick={onResumeWorkspace}
                className="inline-flex h-10 items-center gap-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 px-5 text-sm font-medium text-slate-800 dark:text-slate-100 hover:border-[#0D6E52] hover:text-[#0D6E52] dark:hover:text-emerald-400 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                <span>{activeDocName ? 'Resume workbook' : 'Open browser workspace'}</span>
              </button>

              <button
                type="button"
                onClick={() => scrollToSection('docs')}
                className="inline-flex h-10 items-center gap-1 px-2 text-sm font-medium text-slate-600 dark:text-slate-400 hover:text-[#0D6E52] dark:hover:text-emerald-400 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                <span>Read docs</span>
                <ChevronRight className="h-4 w-4" />
              </button>
            </div>

            {!isInstalled && (
              <div className="flex flex-col sm:flex-row sm:items-center gap-3 rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 px-4 py-3 max-w-xl">
                <PWAInstallButton />
                <p className="text-xs leading-relaxed text-slate-600 dark:text-slate-400">
                  For the best offline performance, install FolioSheets as a Chrome web app so it
                  launches quickly and works reliably without an internet connection.
                </p>
              </div>
            )}

            {!localSupported && (
              <p className="text-xs leading-relaxed text-slate-500 dark:text-slate-400 max-w-lg">
                Direct local folder syncing requires Chrome or Edge on desktop. Your offline
                Browser Workspace works in every browser.
              </p>
            )}

            <p className="text-xs leading-relaxed text-slate-500 dark:text-slate-400 max-w-xl border-t border-slate-200 dark:border-slate-800 pt-4">
              <span className="font-medium text-slate-700 dark:text-slate-300">
                “Using AI so you don't have to”
              </span>
              <span className="mx-2 text-slate-300 dark:text-slate-700" aria-hidden="true">
                ·
              </span>
              <span>Created in large part with Google AI Studio</span>
              <span className="mx-2 text-slate-300 dark:text-slate-700" aria-hidden="true">
                ·
              </span>
              <a
                href="mailto:afolsomdev@gmail.com"
                className="font-medium text-[#0D6E52] dark:text-emerald-400 hover:underline"
              >
                afolsomdev@gmail.com
              </a>
            </p>
          </div>

          {/* Right: Saved Root Folders Selector */}
          <div className="lg:col-span-6 xl:col-span-5">
            <div className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 overflow-hidden">
              <div className="flex items-center justify-between gap-3 border-b border-slate-200 dark:border-slate-800 px-5 py-3.5">
                <div>
                  <h2 className="text-sm font-semibold text-slate-900 dark:text-slate-100">
                    Saved root folders
                  </h2>
                  <p className="text-xs text-slate-500 dark:text-slate-400 tabular-nums mt-0.5">
                    {sortedRoots.length} of {MAX_SAVED_ROOT_FOLDERS} local folders saved
                  </p>
                </div>
                <button
                  type="button"
                  onClick={handleConnectClick}
                  disabled={connecting}
                  className="inline-flex h-8 items-center gap-1.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 px-3 text-xs font-medium text-slate-700 dark:text-slate-200 hover:border-[#0D6E52] hover:text-[#0D6E52] disabled:opacity-60 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                >
                  <FolderPlus className="h-3.5 w-3.5" />
                  <span>Connect</span>
                </button>
              </div>

              <div className="divide-y divide-slate-100 dark:divide-slate-800/80">
                {/* Browser Workspace row (always available) */}
                <button
                  type="button"
                  onClick={() => void handleBrowserClick()}
                  disabled={busyRootId !== null}
                  className="flex w-full items-center gap-3 px-5 py-3.5 text-left hover:bg-slate-50 dark:hover:bg-slate-800/60 disabled:opacity-60 transition-colors cursor-pointer"
                >
                  <span
                    className={`flex h-9 w-9 shrink-0 items-center justify-center rounded-lg ${
                      backend === 'browser'
                        ? 'bg-[#ECFDF5] dark:bg-emerald-950/60 text-[#0D6E52] dark:text-emerald-400'
                        : 'bg-slate-100 dark:bg-slate-800 text-slate-600 dark:text-slate-400'
                    }`}
                  >
                    <HardDrive className="h-4 w-4" />
                  </span>
                  <div className="min-w-0 flex-1">
                    <div className="truncate text-sm font-semibold text-slate-900 dark:text-slate-100">
                      Browser Workspace
                    </div>
                    <div className="flex items-center gap-1.5 text-xs text-slate-500 dark:text-slate-400 mt-0.5">
                      <span>Offline browser storage</span>
                      {backend === 'browser' && (
                        <>
                          <span aria-hidden="true">·</span>
                          <span className="font-medium text-[#0D6E52] dark:text-emerald-400">
                            Active
                          </span>
                        </>
                      )}
                      {activeDocName && backend === 'browser' && (
                        <>
                          <span aria-hidden="true">·</span>
                          <span className="truncate max-w-[140px]">{activeDocName}</span>
                        </>
                      )}
                    </div>
                  </div>
                  <ChevronRight className="h-4 w-4 shrink-0 text-slate-400" />
                </button>

                {/* Starter tutorial materials note */}
                <div className="flex items-start gap-2.5 bg-[#ECFDF5]/60 dark:bg-emerald-950/25 px-5 py-3">
                  <BookOpen className="h-4 w-4 shrink-0 text-[#0D6E52] dark:text-emerald-400 mt-0.5" />
                  <div className="min-w-0 text-xs leading-relaxed text-slate-600 dark:text-slate-300">
                    <span className="font-semibold text-slate-800 dark:text-slate-100">
                      New to FolioSheets?
                    </span>{' '}
                    Your Browser Workspace includes interactive tutorial materials:{' '}
                    <span className="font-medium text-slate-800 dark:text-slate-200">
                      Welcome &amp; Tutorial.lgrid.json
                    </span>
                    , a sample SQLite database (
                    <span className="font-medium text-slate-800 dark:text-slate-200">
                      Data/Shop Metrics.db
                    </span>
                    ), and linked queries in{' '}
                    <span className="font-medium text-slate-800 dark:text-slate-200">
                      Queries/
                    </span>{' '}
                    covering SQL tables, calculated fields, pivots, charts, dropdowns, conditional
                    formatting, named ranges, links, comments, and a Canvas dashboard.
                  </div>
                </div>

                {/* Pending permission reconnect prompt if applicable */}
                {pendingReconnectName && (
                  <div className="flex items-center justify-between gap-3 bg-amber-50/70 dark:bg-amber-950/30 px-5 py-3">
                    <div className="min-w-0">
                      <div className="truncate text-xs font-semibold text-amber-900 dark:text-amber-200">
                        Reconnect “{pendingReconnectName}”
                      </div>
                      <div className="text-[11px] text-amber-800/80 dark:text-amber-300/80">
                        Browser permission needed to reopen this folder.
                      </div>
                    </div>
                    <button
                      type="button"
                      onClick={() => void onReconnectPending()}
                      className="inline-flex h-8 items-center rounded-md border border-amber-300 dark:border-amber-700 bg-white dark:bg-slate-900 px-3 text-xs font-medium text-amber-900 dark:text-amber-200 hover:bg-amber-100/70 dark:hover:bg-amber-900/40 whitespace-nowrap shrink-0 cursor-pointer"
                    >
                      Allow access
                    </button>
                  </div>
                )}

                {/* Saved Local Root Folders */}
                {sortedRoots.length === 0 ? (
                  <div className="px-5 py-7 text-center">
                    <p className="text-sm font-medium text-slate-700 dark:text-slate-300">
                      No local folders saved yet
                    </p>
                    <p className="mt-1 text-xs leading-relaxed text-slate-500 dark:text-slate-400 max-w-xs mx-auto">
                      Connect a folder on your device to edit spreadsheets and SQLite files in
                      place. Up to {MAX_SAVED_ROOT_FOLDERS} folders can be saved here.
                    </p>
                    <button
                      type="button"
                      onClick={handleConnectClick}
                      disabled={connecting}
                      className="mt-4 inline-flex h-9 items-center gap-1.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 px-4 text-xs font-semibold text-[#0D6E52] dark:text-emerald-400 hover:bg-[#ECFDF5] dark:hover:bg-emerald-950/40 disabled:opacity-60 transition-colors cursor-pointer"
                    >
                      <FolderPlus className="h-3.5 w-3.5" />
                      <span>Connect local folder</span>
                    </button>
                  </div>
                ) : (
                  sortedRoots.map((folder) => {
                    const isActive = backend === 'local' && activeRootId === folder.id;
                    const needsRelink = !folder.handle;
                    const isBusy = busyRootId === folder.id;
                    const isConfirmingRemove = confirmRemoveId === folder.id;
                    return (
                      <div
                        key={folder.id}
                        className="flex items-center gap-2 px-5 py-3 hover:bg-slate-50 dark:hover:bg-slate-800/60 transition-colors"
                      >
                        <button
                          type="button"
                          onClick={() => void handleSelectRootClick(folder)}
                          disabled={busyRootId !== null}
                          className="flex min-w-0 flex-1 items-center gap-3 text-left disabled:opacity-60 cursor-pointer"
                        >
                          <span
                            className={`flex h-9 w-9 shrink-0 items-center justify-center rounded-lg ${
                              isActive
                                ? 'bg-[#ECFDF5] dark:bg-emerald-950/60 text-[#0D6E52] dark:text-emerald-400'
                                : 'bg-slate-100 dark:bg-slate-800 text-slate-600 dark:text-slate-400'
                            }`}
                          >
                            <Folder className="h-4 w-4" />
                          </span>
                          <div className="min-w-0 flex-1">
                            <div className="truncate text-sm font-semibold text-slate-900 dark:text-slate-100">
                              {folder.name}
                            </div>
                            <div className="flex flex-wrap items-center gap-1.5 text-xs text-slate-500 dark:text-slate-400 mt-0.5 tabular-nums">
                              <span>
                                {isBusy
                                  ? 'Opening…'
                                  : isActive
                                    ? 'Active'
                                    : needsRelink
                                      ? 'Re-link to open'
                                      : 'Local folder'}
                              </span>
                              <span aria-hidden="true">·</span>
                              <span>{formatLastUsed(folder.lastUsedAt)}</span>
                            </div>
                          </div>
                        </button>

                        {isConfirmingRemove ? (
                          <div className="flex items-center gap-1.5 shrink-0">
                            <button
                              type="button"
                              onClick={() => void handleRemoveRootClick(folder)}
                              disabled={isBusy}
                              className="inline-flex h-8 items-center rounded-md bg-red-600 px-2.5 text-xs font-medium text-white hover:bg-red-700 whitespace-nowrap cursor-pointer"
                            >
                              Remove
                            </button>
                            <button
                              type="button"
                              onClick={() => setConfirmRemoveId(null)}
                              className="inline-flex h-8 items-center rounded-md border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 px-2.5 text-xs font-medium text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-700 whitespace-nowrap cursor-pointer"
                            >
                              Cancel
                            </button>
                          </div>
                        ) : (
                          <button
                            type="button"
                            onClick={() => setConfirmRemoveId(folder.id)}
                            disabled={busyRootId !== null}
                            className="inline-flex h-8 w-8 shrink-0 items-center justify-center rounded-md text-slate-400 hover:bg-red-50 dark:hover:bg-red-950/40 hover:text-red-600 dark:hover:text-red-400 transition-colors cursor-pointer"
                            title={`Remove ${folder.name} from saved folders`}
                            aria-label={`Remove ${folder.name} from saved folders`}
                          >
                            <Trash2 className="h-3.5 w-3.5" />
                          </button>
                        )}
                      </div>
                    );
                  })
                )}
              </div>
            </div>
          </div>
        </section>

        {/* Capability Overview Strip */}
        <section
          id="overview"
          aria-labelledby="overview-heading"
          className="border-t border-slate-200 dark:border-slate-800 py-12 sm:py-14 scroll-mt-14"
        >
          <h2 id="overview-heading" className="sr-only">
            What FolioSheets includes
          </h2>
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-8">
            {CAPABILITIES.map(({ icon: Icon, title, description }) => (
              <div key={title} className="space-y-2.5">
                <Icon className="h-5 w-5 text-[#0D6E52] dark:text-emerald-400" strokeWidth={1.85} />
                <h3 className="text-sm font-semibold text-slate-900 dark:text-slate-100">
                  {title}
                </h3>
                <p className="text-xs sm:text-[13px] leading-relaxed text-slate-600 dark:text-slate-400">
                  {description}
                </p>
              </div>
            ))}
          </div>
        </section>

        {/* About & Support Section */}
        <section
          id="about"
          aria-labelledby="about-heading"
          className="border-t border-slate-200 dark:border-slate-800 py-12 sm:py-14 scroll-mt-14"
        >
          <div className="grid grid-cols-1 md:grid-cols-12 gap-6 md:gap-8 rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-6 sm:p-8">
            <div className="md:col-span-7 space-y-2.5">
              <p className="text-xs font-semibold tracking-wide text-[#0D6E52] dark:text-emerald-400">
                Using AI so you don't have to
              </p>
              <h2
                id="about-heading"
                className="text-lg sm:text-xl font-bold tracking-tight text-slate-900 dark:text-slate-100"
              >
                Built in large part with Google AI Studio
              </h2>
              <p className="text-sm leading-relaxed text-slate-600 dark:text-slate-400 max-w-[60ch]">
                FolioSheets was designed and developed in large part using Google AI Studio—turning
                AI-assisted development into a fast, private, offline-first spreadsheet workspace
                you can use right in your browser without needing AI features inside your sheets.
              </p>
            </div>

            <div className="md:col-span-5 flex flex-col justify-center md:items-end gap-4 md:border-l md:border-slate-200 dark:md:border-slate-800 md:pl-8">
              <div className="flex flex-col md:items-end gap-2">
                <div className="text-xs font-medium text-slate-500 dark:text-slate-400">
                  Questions, feedback, or bug reports?
                </div>
                <a
                  href="mailto:afolsomdev@gmail.com"
                  className="inline-flex h-10 items-center gap-2 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 px-4 text-sm font-medium text-slate-900 dark:text-slate-100 hover:border-[#0D6E52] hover:text-[#0D6E52] dark:hover:text-emerald-400 transition-colors"
                >
                  <Mail className="h-4 w-4 text-[#0D6E52] dark:text-emerald-400 shrink-0" />
                  <span>afolsomdev@gmail.com</span>
                </a>
              </div>

              <div className="flex flex-col md:items-end gap-2">
                <div className="text-xs font-medium text-slate-500 dark:text-slate-400 md:text-right">
                  Want to inspect how FolioSheets works? View the app&apos;s code on GitHub.
                </div>
                <a
                  href="https://github.com/afolsom/folio_sheets"
                  target="_blank"
                  rel="noopener noreferrer"
                  className="inline-flex h-10 items-center gap-2 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 px-4 text-sm font-medium text-slate-900 dark:text-slate-100 hover:border-[#0D6E52] hover:text-[#0D6E52] dark:hover:text-emerald-400 transition-colors"
                >
                  <Code2 className="h-4 w-4 text-[#0D6E52] dark:text-emerald-400 shrink-0" />
                  <span>github.com/afolsom/folio_sheets</span>
                  <ExternalLink className="h-3.5 w-3.5 text-slate-400 shrink-0" />
                </a>
              </div>
            </div>
          </div>
        </section>

        {/* Full In-App Documentation Section */}
        <section
          id="docs"
          aria-labelledby="home-docs-heading"
          className="border-t border-slate-200 dark:border-slate-800 py-12 sm:py-14 scroll-mt-14"
        >
          <div className="pb-6">
            <h2
              id="home-docs-heading"
              className="text-xl sm:text-2xl font-bold tracking-tight text-slate-900 dark:text-slate-100"
            >
              Documentation
            </h2>
            <p className="mt-1 text-sm text-slate-600 dark:text-slate-400">
              Complete guides for FolioSheets features, formula functions, and keyboard shortcuts.
            </p>
          </div>

          <Suspense
            fallback={
              <div className="flex h-[680px] w-full items-center justify-center rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 text-xs text-slate-400">
                Loading documentation…
              </div>
            }
          >
            <DocsBrowser variant="embedded" initialTab="features" />
          </Suspense>
        </section>

        {/* Changelog Section */}
        <section
          id="changelog"
          aria-labelledby="changelog-heading"
          className="border-t border-slate-200 dark:border-slate-800 py-12 sm:py-14 scroll-mt-14"
        >
          <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-4 pb-6">
            <div>
              <h2
                id="changelog-heading"
                className="text-xl sm:text-2xl font-bold tracking-tight text-slate-900 dark:text-slate-100"
              >
                Changelog
              </h2>
              <p className="mt-1 text-sm text-slate-600 dark:text-slate-400">
                Latest features, improvements, and fixes in FolioSheets.
              </p>
            </div>

            <div
              role="tablist"
              aria-label="Filter changelog"
              className="flex items-center gap-1 overflow-x-auto rounded-lg bg-slate-100 dark:bg-slate-800/80 p-1 shrink-0"
            >
              {CHANGELOG_CATEGORIES.map((cat) => {
                const active = changelogFilter === cat;
                return (
                  <button
                    key={cat}
                    type="button"
                    role="tab"
                    aria-selected={active}
                    onClick={() => setChangelogFilter(cat)}
                    className={`rounded-md px-3 py-1.5 text-xs font-medium whitespace-nowrap shrink-0 transition-colors cursor-pointer ${
                      active
                        ? 'bg-white dark:bg-slate-900 text-slate-900 dark:text-slate-100 shadow-xs'
                        : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-100'
                    }`}
                  >
                    {cat}
                  </button>
                );
              })}
            </div>
          </div>

          <div className="divide-y divide-slate-200 dark:divide-slate-800 border-t border-b border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 rounded-xl overflow-hidden">
            {filteredChangelog.map((entry) => (
              <article
                key={entry.id}
                className="grid grid-cols-1 md:grid-cols-12 gap-3 md:gap-8 px-5 py-5 sm:px-6"
              >
                <div className="md:col-span-3 text-xs text-slate-500 dark:text-slate-400 tabular-nums md:pt-0.5">
                  <div className="font-medium text-slate-700 dark:text-slate-300">{entry.date}</div>
                  <div className="mt-0.5">{entry.category}</div>
                </div>
                <div className="md:col-span-9 space-y-2">
                  <h3 className="text-sm sm:text-[15px] font-semibold text-slate-900 dark:text-slate-100">
                    {entry.title}
                  </h3>
                  <p className="text-xs sm:text-sm leading-relaxed text-slate-600 dark:text-slate-400 max-w-[68ch]">
                    {entry.summary}
                  </p>
                  <ul className="space-y-1 pt-0.5 text-xs sm:text-[13px] leading-relaxed text-slate-600 dark:text-slate-400 list-disc pl-4 max-w-[68ch]">
                    {entry.highlights.map((item, idx) => (
                      <li key={idx}>{item}</li>
                    ))}
                  </ul>
                </div>
              </article>
            ))}
          </div>
        </section>
      </main>

      <footer className="border-t border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900">
        <div className="mx-auto flex flex-col sm:flex-row sm:items-center justify-between gap-3 max-w-6xl px-4 sm:px-6 py-6 text-xs text-slate-500 dark:text-slate-400">
          <div className="flex flex-wrap items-center gap-x-2 gap-y-1">
            <span>FolioSheets · Created in large part with Google AI Studio</span>
            <span aria-hidden="true">·</span>
            <span className="italic text-slate-600 dark:text-slate-300">
              Using AI so you don't have to
            </span>
          </div>
          <div className="flex flex-wrap items-center gap-5">
            <a
              href="mailto:afolsomdev@gmail.com"
              className="hover:text-slate-900 dark:hover:text-slate-100 transition-colors"
            >
              Support
            </a>
            <button
              type="button"
              onClick={() => scrollRef.current?.scrollTo({ top: 0, behavior: 'smooth' })}
              className="hover:text-slate-900 dark:hover:text-slate-100 transition-colors cursor-pointer"
            >
              Back to top
            </button>
            <button
              type="button"
              onClick={onResumeWorkspace}
              className="font-medium text-[#0D6E52] dark:text-emerald-400 hover:underline cursor-pointer"
            >
              Open Workspace
            </button>
          </div>
        </div>
      </footer>
    </div>
  );
};
