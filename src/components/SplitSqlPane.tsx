import { ArrowLeftRight, FileCode2, Maximize2, Save, X } from 'lucide-react';
import React, {
  forwardRef,
  useCallback,
  useEffect,
  useImperativeHandle,
  useRef,
  useState,
} from 'react';
import type {
  SqliteQueryResult,
  SqliteSession,
  SqliteTableInfo,
} from '../spreadsheet/sqliteClient';
import type { StorageBackend, WorkspaceEntry } from '../spreadsheet/types';
import {
  baseNameOf,
  readWorkspaceFile,
  writeWorkspaceFile,
} from '../storage/fileSystem';
import type { SplitPaneHandle } from './SplitPaneViewer';
import { SqlIdeWorkspace } from './SqlIdeWorkspace';

export interface SplitSqlPaneProps {
  filePath: string;
  side: 'left' | 'right';
  backend: StorageBackend;
  localRoot: FileSystemDirectoryHandle | null;
  renameSignal: { from: string; to: string; seq: number } | null;
  deletedPathsRef: React.MutableRefObject<Set<string>>;
  session: SqliteSession | null;
  tables: SqliteTableInfo[];
  workspaceDbFiles: WorkspaceEntry[];
  hasActiveWorkbook: boolean;
  hasActiveSheet: boolean;
  darkMode?: boolean;
  onSwapSides: () => void;
  onPromoteToMain: (filePath: string) => void;
  onClose: () => void;
  onOpenWorkspaceDb: (entry: WorkspaceEntry) => void | Promise<void>;
  onPickLocalDbFile: (file: File) => void | Promise<void>;
  onDatabaseChanged: () => void;
  onInsertResult: (
    result: SqliteQueryResult,
    tabName: string,
    mode: 'new-sheet' | 'replace-sheet',
    query: string,
    options: {
      createAsTable: boolean;
      tableName: string;
      sqlFilePath: string;
      sqlFileName: string;
    },
  ) => void;
  onNotify: (message: string, tone?: 'ok' | 'err') => void;
}

interface LoadedSqlSplitDoc {
  path: string;
  name: string;
  backend: StorageBackend;
  content: string;
  isDirty: boolean;
  saving: boolean;
  saveError?: boolean;
}

function withSaveTimeout(promise: Promise<void>, ms = 1200): Promise<void> {
  return Promise.race([
    promise.catch(() => {}),
    new Promise<void>((resolve) => {
      window.setTimeout(resolve, ms);
    }),
  ]);
}

export const SplitSqlPane = forwardRef<SplitPaneHandle, SplitSqlPaneProps>(
  (
    {
      filePath,
      side,
      backend,
      localRoot,
      renameSignal,
      deletedPathsRef,
      session,
      tables,
      workspaceDbFiles,
      hasActiveWorkbook,
      hasActiveSheet,
      darkMode = false,
      onSwapSides,
      onPromoteToMain,
      onClose,
      onOpenWorkspaceDb,
      onPickLocalDbFile,
      onDatabaseChanged,
      onInsertResult,
      onNotify,
    },
    ref,
  ) => {
    const [doc, setDoc] = useState<LoadedSqlSplitDoc | null>(null);
    const [loading, setLoading] = useState(true);
    const [error, setError] = useState<string | null>(null);

    const docRef = useRef<LoadedSqlSplitDoc | null>(null);
    docRef.current = doc;
    const autoSaveTimerRef = useRef<number | null>(null);
    const lastRenamedToRef = useRef<string | null>(null);

    const isDeletedPath = useCallback(
      (targetPath: string) => {
        if (deletedPathsRef.current.has(targetPath)) return true;
        for (const del of deletedPathsRef.current) {
          if (targetPath.startsWith(`${del}/`)) return true;
        }
        return false;
      },
      [deletedPathsRef],
    );

    const persistDoc = useCallback(
      async (target: LoadedSqlSplitDoc): Promise<void> => {
        if (isDeletedPath(target.path)) return;
        setDoc((prev) =>
          prev && prev.path === target.path
            ? { ...prev, saving: true, saveError: false }
            : prev,
        );
        try {
          await writeWorkspaceFile(target.backend, localRoot, target.path, target.content);
          setDoc((prev) =>
            prev && prev.path === target.path
              ? {
                  ...prev,
                  saving: false,
                  saveError: false,
                  isDirty: prev.content === target.content ? false : prev.isDirty,
                }
              : prev,
          );
        } catch (err) {
          setDoc((prev) =>
            prev && prev.path === target.path
              ? { ...prev, saving: false, saveError: true }
              : prev,
          );
          onNotify(err instanceof Error ? err.message : 'Split SQL save failed', 'err');
        }
      },
      [isDeletedPath, localRoot, onNotify],
    );

    const flushSave = useCallback(async (): Promise<void> => {
      if (autoSaveTimerRef.current !== null) {
        window.clearTimeout(autoSaveTimerRef.current);
        autoSaveTimerRef.current = null;
      }
      const current = docRef.current;
      if (current && current.isDirty) {
        await persistDoc(current);
      }
    }, [persistDoc]);

    useImperativeHandle(ref, () => ({ flushSave }), [flushSave]);

    const handleCloseClick = useCallback(() => {
      void withSaveTimeout(flushSave()).then(() => {
        onClose();
      });
    }, [flushSave, onClose]);

    const handlePromoteClick = useCallback(() => {
      const targetPath = docRef.current?.path || filePath;
      void withSaveTimeout(flushSave()).then(() => {
        onPromoteToMain(targetPath);
      });
    }, [flushSave, onPromoteToMain, filePath]);

    // Sync path on sidebar rename/move without reloading or dropping edits
    useEffect(() => {
      if (!renameSignal) return;
      const current = docRef.current;
      if (!current) return;
      if (current.path === renameSignal.from) {
        lastRenamedToRef.current = renameSignal.to;
        setDoc({
          ...current,
          path: renameSignal.to,
          name: baseNameOf(renameSignal.to),
        });
      } else if (current.path.startsWith(`${renameSignal.from}/`)) {
        const updated = `${renameSignal.to}${current.path.slice(renameSignal.from.length)}`;
        lastRenamedToRef.current = updated;
        setDoc({ ...current, path: updated });
      }
    }, [renameSignal]);

    // Load file content when filePath or backend changes
    useEffect(() => {
      if (lastRenamedToRef.current === filePath) {
        lastRenamedToRef.current = null;
        return;
      }
      let cancelled = false;
      const load = async () => {
        setLoading(true);
        setError(null);
        try {
          const content = await readWorkspaceFile(backend, localRoot, filePath);
          if (cancelled) return;
          setDoc({
            path: filePath,
            name: baseNameOf(filePath),
            backend,
            content,
            isDirty: false,
            saving: false,
          });
        } catch (err) {
          if (cancelled) return;
          setDoc(null);
          setError(err instanceof Error ? err.message : 'Could not open SQL file');
        } finally {
          if (!cancelled) setLoading(false);
        }
      };
      void load();
      return () => {
        cancelled = true;
      };
    }, [filePath, backend, localRoot]);

    // Debounced auto-save for split SQL edits
    useEffect(() => {
      if (!doc || !doc.isDirty) return;
      if (autoSaveTimerRef.current !== null) {
        window.clearTimeout(autoSaveTimerRef.current);
      }
      autoSaveTimerRef.current = window.setTimeout(() => {
        autoSaveTimerRef.current = null;
        const current = docRef.current;
        if (current && current.isDirty) {
          void persistDoc(current);
        }
      }, 900);
      return () => {
        if (autoSaveTimerRef.current !== null) {
          window.clearTimeout(autoSaveTimerRef.current);
          autoSaveTimerRef.current = null;
        }
      };
    }, [doc?.content, doc?.isDirty, persistDoc]);

    // Best-effort flush on tab hide / close
    useEffect(() => {
      const flushOnExit = () => {
        const current = docRef.current;
        if (!current || !current.isDirty) return;
        if (autoSaveTimerRef.current !== null) {
          window.clearTimeout(autoSaveTimerRef.current);
          autoSaveTimerRef.current = null;
        }
        void persistDoc(current);
      };
      const onVis = () => {
        if (document.visibilityState === 'hidden') flushOnExit();
      };
      window.addEventListener('pagehide', flushOnExit);
      document.addEventListener('visibilitychange', onVis);
      return () => {
        window.removeEventListener('pagehide', flushOnExit);
        document.removeEventListener('visibilitychange', onVis);
      };
    }, [persistDoc]);

    const borderClass =
      side === 'left'
        ? 'border-b md:border-b-0 md:border-r border-slate-200'
        : 'border-t md:border-t-0 md:border-l border-slate-200';

    const saveLabel = doc?.saving
      ? 'Saving…'
      : doc?.saveError
        ? 'Save error'
        : doc?.isDirty
          ? 'Unsaved'
          : 'Saved';

    const headerBar = (
      <div className="flex h-9 shrink-0 items-center justify-between gap-2 border-b border-slate-200 bg-slate-50/90 px-2.5">
        <div className="flex min-w-0 flex-1 items-center gap-1.5">
          <FileCode2
            className={`h-3.5 w-3.5 shrink-0 ${error ? 'text-red-500' : 'text-[#0D6E52]'}`}
          />
          <span
            className="truncate text-xs font-semibold text-slate-800"
            title={doc?.path ?? filePath}
          >
            {doc?.name ?? baseNameOf(filePath)}
          </span>
          {doc && (
            <span
              className={`hidden sm:inline shrink-0 whitespace-nowrap text-[11px] ${
                doc.saveError
                  ? 'text-red-600'
                  : doc.isDirty
                    ? 'text-amber-700'
                    : 'text-slate-400'
              }`}
            >
              {saveLabel}
            </span>
          )}
        </div>

        <div className="flex shrink-0 items-center gap-0.5">
          {doc?.isDirty && (
            <button
              type="button"
              onClick={() => void flushSave()}
              className="rounded p-1 text-slate-500 hover:bg-slate-200/70 hover:text-[#0D6E52] cursor-pointer whitespace-nowrap shrink-0"
              title="Save split file"
              aria-label="Save split file"
            >
              <Save className="h-3.5 w-3.5" />
            </button>
          )}
          <button
            type="button"
            onClick={onSwapSides}
            className="rounded p-1 text-slate-500 hover:bg-slate-200/70 hover:text-slate-800 cursor-pointer whitespace-nowrap shrink-0"
            title="Swap left and right sides"
            aria-label="Swap left and right sides"
          >
            <ArrowLeftRight className="h-3.5 w-3.5" />
          </button>
          <button
            type="button"
            onClick={handlePromoteClick}
            className="rounded p-1 text-slate-500 hover:bg-slate-200/70 hover:text-[#0D6E52] cursor-pointer whitespace-nowrap shrink-0"
            title="Open as main editor"
            aria-label="Open as main editor"
          >
            <Maximize2 className="h-3.5 w-3.5" />
          </button>
          <button
            type="button"
            onClick={handleCloseClick}
            className="rounded p-1 text-slate-500 hover:bg-red-50 hover:text-red-600 cursor-pointer whitespace-nowrap shrink-0"
            title="Close split view"
            aria-label="Close split view"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
      </div>
    );

    if (loading) {
      return (
        <section
          data-split-pane="true"
          className={`flex h-full min-h-0 flex-col overflow-hidden bg-slate-50 ${borderClass}`}
        >
          {headerBar}
          <div className="flex flex-1 items-center justify-center text-xs text-slate-400">
            Loading SQL file…
          </div>
        </section>
      );
    }

    if (error || !doc) {
      return (
        <section
          data-split-pane="true"
          className={`flex h-full min-h-0 flex-col overflow-hidden bg-slate-50 ${borderClass}`}
        >
          {headerBar}
          <div className="flex flex-1 flex-col items-center justify-center gap-2 p-6 text-center">
            <p className="text-xs font-medium text-red-600">
              {error ?? 'Could not open SQL file.'}
            </p>
            <button
              type="button"
              onClick={onClose}
              className="rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
            >
              Close split
            </button>
          </div>
        </section>
      );
    }

    return (
      <section
        data-split-pane="true"
        aria-label={`Split view: ${doc.name}`}
        className={`flex h-full min-h-0 flex-col overflow-hidden bg-slate-50 ${borderClass}`}
      >
        {headerBar}
        <div className="flex flex-1 min-h-0 flex-col overflow-hidden">
          <SqlIdeWorkspace
            filePath={doc.path}
            fileName={doc.name}
            content={doc.content}
            isDirty={doc.isDirty}
            saving={doc.saving}
            session={session}
            tables={tables}
            workspaceDbFiles={workspaceDbFiles}
            hasActiveWorkbook={hasActiveWorkbook}
            hasActiveSheet={hasActiveSheet}
            defaultSidebarOpen={false}
            embeddedSplitHeader
            darkMode={darkMode}
            onChangeContent={(next) =>
              setDoc((prev) =>
                prev && prev.path === doc.path
                  ? { ...prev, content: next, isDirty: true }
                  : prev,
              )
            }
            onSaveFile={() => void flushSave()}
            onCloseIde={handleCloseClick}
            onOpenWorkspaceDb={onOpenWorkspaceDb}
            onPickLocalDbFile={onPickLocalDbFile}
            onDatabaseChanged={onDatabaseChanged}
            onInsertResult={onInsertResult}
            onNotify={onNotify}
          />
        </div>
      </section>
    );
  },
);

SplitSqlPane.displayName = 'SplitSqlPane';
