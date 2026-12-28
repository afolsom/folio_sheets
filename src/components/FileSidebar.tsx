import {
  Check,
  ChevronDown,
  ChevronRight,
  Database,
  FileCode2,
  FilePlus,
  FileSpreadsheet,
  FileText,
  Folder,
  FolderInput,
  FolderOpen,
  FolderPlus,
  HardDrive,
  Home,
  Link2,
  ListPlus,
  MoreHorizontal,
  PanelLeft,
  PanelRight,
  Pencil,
  RefreshCw,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import React, { useEffect, useRef, useState } from 'react';
import type { StorageBackend, WorkspaceEntry } from '../spreadsheet/types';
import {
  MAX_SAVED_ROOT_FOLDERS,
  type SavedRootFolder,
  getSidebarDisplayName,
  isSpreadsheetFile,
  isSqlFile,
  isSqliteFile,
  supportsLocalFolderAccess,
} from '../storage/fileSystem';
import { ContextMenu, type ContextMenuItem } from './ContextMenu';

interface FileSidebarProps {
  open: boolean;
  onCloseMobile: () => void;
  backend: StorageBackend;
  rootName: string;
  savedRoots: SavedRootFolder[];
  activeRootId: string | null;
  entries: WorkspaceEntry[];
  activeFilePath: string | null;
  secondaryFilePath?: string | null;
  secondarySide?: 'left' | 'right';
  pendingReconnectName: string | null;
  onReconnect: () => void;
  onConnectLocalFolder: () => void;
  onSelectSavedRoot: (folder: SavedRootFolder) => void;
  onRemoveSavedRoot: (folder: SavedRootFolder) => void;
  onSwitchToBrowserWorkspace: () => void;
  onRefresh: () => void;
  onOpenFile: (entry: WorkspaceEntry) => void;
  onOpenSplit?: (entry: WorkspaceEntry, side: 'left' | 'right') => void;
  onCloseSplit?: () => void;
  onDragFileStart?: (entry: WorkspaceEntry) => void;
  onDragFileEnd?: () => void;
  onRequestNewFile: (parentDir: string) => void;
  onRequestNewFolder: (parentDir: string) => void;
  onRequestMove: (entry: WorkspaceEntry) => void;
  onRequestRename: (entry: WorkspaceEntry) => void;
  onRequestDelete: (entry: WorkspaceEntry) => void;
  onCopyLink: (entry: WorkspaceEntry) => void;
  onDragMove: (srcPath: string, destDir: string) => void;
  onOpenDataEntry?: () => void;
  onOpenSqlite?: () => void;
  onImportCsv?: () => void;
  onReturnHome?: () => void;
}

export const FileSidebar: React.FC<FileSidebarProps> = React.memo(({
  open,
  onCloseMobile,
  backend,
  rootName,
  savedRoots,
  activeRootId,
  entries,
  activeFilePath,
  secondaryFilePath,
  secondarySide,
  pendingReconnectName,
  onReconnect,
  onConnectLocalFolder,
  onSelectSavedRoot,
  onRemoveSavedRoot,
  onSwitchToBrowserWorkspace,
  onRefresh,
  onOpenFile,
  onOpenSplit,
  onCloseSplit,
  onDragFileStart,
  onDragFileEnd,
  onRequestNewFile,
  onRequestNewFolder,
  onRequestMove,
  onRequestRename,
  onRequestDelete,
  onCopyLink,
  onDragMove,
  onOpenDataEntry,
  onOpenSqlite,
  onImportCsv,
  onReturnHome,
}) => {
  const [expanded, setExpanded] = useState<Set<string>>(() => new Set(['Templates']));
  const [menuPath, setMenuPath] = useState<string | null>(null);
  const [contextMenu, setContextMenu] = useState<{
    x: number;
    y: number;
    entry: WorkspaceEntry;
  } | null>(null);
  const [rootPickerOpen, setRootPickerOpen] = useState(false);
  const [dropTarget, setDropTarget] = useState<string | null>(null);
  const [isDesktop, setIsDesktop] = useState<boolean>(() =>
    typeof window !== 'undefined' ? window.matchMedia('(min-width: 768px)').matches : true,
  );
  const [desktopWidth, setDesktopWidth] = useState<number>(() => {
    if (typeof window === 'undefined') return 256;
    try {
      const saved = Number(window.localStorage.getItem('foliosheets-sidebar-width'));
      if (Number.isFinite(saved) && saved >= 180 && saved <= 480) return Math.round(saved);
    } catch {
      // Ignore storage errors
    }
    return 256;
  });
  const [sidebarResizing, setSidebarResizing] = useState(false);
  const resizeStartRef = useRef<{ startX: number; startW: number } | null>(null);
  const latestWidthRef = useRef(desktopWidth);
  latestWidthRef.current = desktopWidth;
  const menuRef = useRef<HTMLDivElement>(null);
  const rootPickerRef = useRef<HTMLDivElement>(null);
  const localSupported = supportsLocalFolderAccess();
  const isAtRootLimit = savedRoots.length >= MAX_SAVED_ROOT_FOLDERS;

  useEffect(() => {
    if (!sidebarResizing) return;
    const onMove = (e: PointerEvent) => {
      const st = resizeStartRef.current;
      if (!st) return;
      const next = Math.max(180, Math.min(480, Math.round(st.startW + (e.clientX - st.startX))));
      setDesktopWidth(next);
    };
    const onUp = () => {
      setSidebarResizing(false);
      resizeStartRef.current = null;
      try {
        window.localStorage.setItem('foliosheets-sidebar-width', String(latestWidthRef.current));
      } catch {
        // Ignore storage errors
      }
    };
    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp);
    window.addEventListener('pointercancel', onUp);
    return () => {
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
      window.removeEventListener('pointercancel', onUp);
    };
  }, [sidebarResizing]);

  useEffect(() => {
    if (typeof window === 'undefined') return;
    const mq = window.matchMedia('(min-width: 768px)');
    const onChange = (e: MediaQueryListEvent) => setIsDesktop(e.matches);
    setIsDesktop(mq.matches);
    mq.addEventListener('change', onChange);
    return () => mq.removeEventListener('change', onChange);
  }, []);

  useEffect(() => {
    const handleOutside = (e: MouseEvent) => {
      const target = e.target as Element | null;
      if (
        menuRef.current &&
        !menuRef.current.contains(target as Node) &&
        !target?.closest?.('[data-entry-menu="true"]')
      ) {
        setMenuPath(null);
      }
      if (
        rootPickerRef.current &&
        !rootPickerRef.current.contains(target as Node) &&
        !target?.closest?.('[data-root-picker="true"]')
      ) {
        setRootPickerOpen(false);
      }
    };
    const handleEsc = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setMenuPath(null);
        setRootPickerOpen(false);
      }
    };
    if (menuPath || rootPickerOpen) {
      document.addEventListener('mousedown', handleOutside);
      document.addEventListener('keydown', handleEsc);
      return () => {
        document.removeEventListener('mousedown', handleOutside);
        document.removeEventListener('keydown', handleEsc);
      };
    }
  }, [menuPath, rootPickerOpen]);

  const toggleFolder = (path: string) => {
    setExpanded((prev) => {
      const next = new Set(prev);
      if (next.has(path)) next.delete(path);
      else next.add(path);
      return next;
    });
  };

  const dragStartRafRef = useRef<number | null>(null);

  useEffect(() => {
    return () => {
      if (dragStartRafRef.current !== null) {
        window.cancelAnimationFrame(dragStartRafRef.current);
      }
    };
  }, []);

  const handleDragStart = (e: React.DragEvent, entry: WorkspaceEntry) => {
    e.dataTransfer.setData('text/ledgergrid-path', entry.path);
    e.dataTransfer.setData('text/plain', entry.path);
    e.dataTransfer.effectAllowed = 'copyMove';
    if (entry.type !== 'directory' && (isSpreadsheetFile(entry.name) || isSqlFile(entry.name))) {
      if (dragStartRafRef.current !== null) {
        window.cancelAnimationFrame(dragStartRafRef.current);
      }
      dragStartRafRef.current = window.requestAnimationFrame(() => {
        dragStartRafRef.current = null;
        onDragFileStart?.(entry);
      });
    }
  };

  const handleDragEnd = () => {
    if (dragStartRafRef.current !== null) {
      window.cancelAnimationFrame(dragStartRafRef.current);
      dragStartRafRef.current = null;
    }
    setDropTarget(null);
    onDragFileEnd?.();
  };

  const handleDropOnFolder = (e: React.DragEvent, destDir: string) => {
    e.preventDefault();
    e.stopPropagation();
    const srcPath = e.dataTransfer.getData('text/ledgergrid-path');
    setDropTarget(null);
    if (!srcPath) return;
    if (srcPath === destDir || destDir.startsWith(`${srcPath}/`)) return;
    onDragMove(srcPath, destDir);
    if (destDir) {
      setExpanded((prev) => new Set(prev).add(destDir));
    }
  };

  const renderTree = (items: WorkspaceEntry[], depth = 0): React.ReactNode => {
    if (items.length === 0 && depth === 0) {
      return (
        <div className="px-4 py-8 text-center">
          <p className="text-xs text-slate-500">No files in this folder yet.</p>
          <button
            type="button"
            onClick={() => onRequestNewFile('')}
            className="mt-3 inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] cursor-pointer"
          >
            <FilePlus className="h-3.5 w-3.5" />
            New spreadsheet
          </button>
        </div>
      );
    }

    return items.map((entry) => {
      const isDir = entry.type === 'directory';
      const isOpen = expanded.has(entry.path);
      const isActive = activeFilePath === entry.path;
      const isSecondary = !isActive && Boolean(secondaryFilePath) && secondaryFilePath === entry.path;
      const isDb = !isDir && isSqliteFile(entry.name);
      const isSql = !isDir && isSqlFile(entry.name);
      const isSupported = isDir || isSpreadsheetFile(entry.name) || isDb || isSql;
      const isMenuOpen = menuPath === entry.path;
      const isDropOver = dropTarget === entry.path;
      const displayName = getSidebarDisplayName(entry.name, entry.type);

      return (
        <div key={entry.path}>
          <div
            draggable={!isMenuOpen}
            onDragStart={(e) => handleDragStart(e, entry)}
            onDragEnd={handleDragEnd}
            onDragOver={(e) => {
              if (!isDir) return;
              e.preventDefault();
              e.dataTransfer.dropEffect = 'move';
              if (dropTarget !== entry.path) setDropTarget(entry.path);
            }}
            onDragLeave={() => {
              if (dropTarget === entry.path) setDropTarget(null);
            }}
            onDrop={(e) => {
              if (isDir) handleDropOnFolder(e, entry.path);
            }}
            onContextMenu={(e) => {
              e.preventDefault();
              e.stopPropagation();
              setMenuPath(null);
              setContextMenu({ x: e.clientX, y: e.clientY, entry });
            }}
            className={`group relative flex items-center gap-1 pr-2 py-1.5 text-xs select-none transition-colors rounded-md mx-1.5 min-h-[34px] md:min-h-[30px] ${
              isDropOver
                ? 'bg-[#D1FAE5] text-[#065F46] ring-1 ring-[#0D6E52]'
                : isActive
                  ? 'bg-[#ECFDF5] text-[#065F46] font-semibold'
                  : isSecondary
                    ? 'bg-slate-200/75 text-slate-900 font-medium'
                    : isSupported
                      ? 'text-slate-700 hover:bg-slate-200/60'
                      : 'text-slate-400 hover:bg-slate-100'
            }`}
            style={{ paddingLeft: `${8 + depth * 14}px` }}
          >
            <button
              type="button"
              onClick={() => {
                if (isDir) {
                  toggleFolder(entry.path);
                } else if (isSupported) {
                  onOpenFile(entry);
                  if (!isDesktop) onCloseMobile();
                }
              }}
              className={`flex flex-1 items-center gap-1.5 min-w-0 text-left ${
                isSupported ? 'cursor-pointer' : 'cursor-default'
              }`}
              title={entry.path}
            >
              {isDir ? (
                <>
                  {isOpen ? (
                    <ChevronDown className="h-3.5 w-3.5 shrink-0 text-slate-400" />
                  ) : (
                    <ChevronRight className="h-3.5 w-3.5 shrink-0 text-slate-400" />
                  )}
                  {isOpen ? (
                    <FolderOpen className="h-4 w-4 shrink-0 text-[#0D6E52]" />
                  ) : (
                    <Folder className="h-4 w-4 shrink-0 text-slate-500" />
                  )}
                </>
              ) : (
                <>
                  <span className="w-3.5 shrink-0" />
                  {isDb ? (
                    <Database className="h-4 w-4 shrink-0 text-[#0D6E52]" />
                  ) : isSql ? (
                    <FileCode2 className={`h-4 w-4 shrink-0 ${isActive ? 'text-[#0D6E52]' : 'text-emerald-600'}`} />
                  ) : entry.kind === 'workbook' ? (
                    <FileSpreadsheet className={`h-4 w-4 shrink-0 ${isActive ? 'text-[#0D6E52]' : 'text-emerald-600'}`} />
                  ) : (
                    <FileText className={`h-4 w-4 shrink-0 ${isSupported ? 'text-slate-500' : 'text-slate-300'}`} />
                  )}
                </>
              )}
              <span className="truncate">{displayName}</span>
            </button>
            {isSecondary && secondarySide && (
              <div className="flex shrink-0 items-center gap-0.5">
                <span
                  className="text-[10px] font-semibold uppercase tracking-wide text-slate-400"
                  aria-label={`Open in ${secondarySide} pane`}
                >
                  {secondarySide === 'left' ? 'L' : 'R'}
                </span>
                {onCloseSplit && (
                  <button
                    type="button"
                    onClick={(e) => {
                      e.stopPropagation();
                      onCloseSplit();
                    }}
                    className="rounded p-0.5 text-slate-400 hover:bg-red-50 hover:text-red-600 cursor-pointer"
                    title="Close split view"
                    aria-label={`Close split view for ${displayName}`}
                  >
                    <X className="h-3 w-3" />
                  </button>
                )}
              </div>
            )}

            <button
              type="button"
              onClick={(e) => {
                e.stopPropagation();
                setMenuPath(isMenuOpen ? null : entry.path);
              }}
              className={`rounded p-1 transition-opacity cursor-pointer shrink-0 ${
                isMenuOpen
                  ? 'opacity-100 bg-slate-200 text-slate-800'
                  : 'opacity-100 md:opacity-0 md:group-hover:opacity-100 text-slate-400 hover:bg-slate-200/80 hover:text-slate-700'
              }`}
              aria-label={`Actions for ${displayName}`}
            >
              <MoreHorizontal className="h-3.5 w-3.5" />
            </button>

            {isMenuOpen && (
              <div
                ref={menuRef}
                data-entry-menu="true"
                className="absolute right-2 top-full z-30 mt-0.5 w-44 rounded-lg border border-slate-200 bg-white py-1 shadow-lg text-xs text-slate-700"
                onMouseDown={(e) => e.stopPropagation()}
                onClick={(e) => e.stopPropagation()}
              >
                {isDir && (
                  <>
                    <button
                      type="button"
                      onClick={() => {
                        setMenuPath(null);
                        setExpanded((prev) => new Set(prev).add(entry.path));
                        onRequestNewFile(entry.path);
                      }}
                      className="flex w-full items-center gap-2 px-3 py-1.5 hover:bg-slate-100 cursor-pointer"
                    >
                      <FilePlus className="h-3.5 w-3.5 text-slate-500" />
                      New file here
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        setMenuPath(null);
                        setExpanded((prev) => new Set(prev).add(entry.path));
                        onRequestNewFolder(entry.path);
                      }}
                      className="flex w-full items-center gap-2 px-3 py-1.5 hover:bg-slate-100 cursor-pointer"
                    >
                      <FolderPlus className="h-3.5 w-3.5 text-slate-500" />
                      New folder here
                    </button>
                    <div className="my-1 border-t border-slate-100" />
                  </>
                )}
                {!isDir && (isSpreadsheetFile(entry.name) || isSqlFile(entry.name)) && (
                  <>
                    {onOpenSplit && (
                      <>
                        <button
                          type="button"
                          onClick={() => {
                            setMenuPath(null);
                            onOpenSplit(entry, 'left');
                            if (!isDesktop) onCloseMobile();
                          }}
                          className="flex w-full items-center gap-2 px-3 py-1.5 hover:bg-slate-100 cursor-pointer"
                        >
                          <PanelLeft className="h-3.5 w-3.5 text-slate-500" />
                          Split left
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            setMenuPath(null);
                            onOpenSplit(entry, 'right');
                            if (!isDesktop) onCloseMobile();
                          }}
                          className="flex w-full items-center gap-2 px-3 py-1.5 hover:bg-slate-100 cursor-pointer"
                        >
                          <PanelRight className="h-3.5 w-3.5 text-slate-500" />
                          Split right
                        </button>
                        {isSecondary && onCloseSplit && (
                          <button
                            type="button"
                            onClick={() => {
                              setMenuPath(null);
                              onCloseSplit();
                            }}
                            className="flex w-full items-center gap-2 px-3 py-1.5 text-red-600 hover:bg-red-50 cursor-pointer"
                          >
                            <X className="h-3.5 w-3.5" />
                            Close split view
                          </button>
                        )}
                        <div className="my-1 border-t border-slate-100" />
                      </>
                    )}
                    {isSpreadsheetFile(entry.name) && (
                      <button
                        type="button"
                        onClick={() => {
                          setMenuPath(null);
                          onCopyLink(entry);
                        }}
                        className="flex w-full items-center gap-2 px-3 py-1.5 hover:bg-slate-100 cursor-pointer"
                      >
                        <Link2 className="h-3.5 w-3.5 text-slate-500" />
                        Copy link
                      </button>
                    )}
                  </>
                )}
                <button
                  type="button"
                  onClick={() => {
                    setMenuPath(null);
                    onRequestMove(entry);
                  }}
                  className="flex w-full items-center gap-2 px-3 py-1.5 hover:bg-slate-100 cursor-pointer"
                >
                  <FolderInput className="h-3.5 w-3.5 text-slate-500" />
                  Move to…
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setMenuPath(null);
                    onRequestRename(entry);
                  }}
                  className="flex w-full items-center gap-2 px-3 py-1.5 hover:bg-slate-100 cursor-pointer"
                >
                  <Pencil className="h-3.5 w-3.5 text-slate-500" />
                  Rename
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setMenuPath(null);
                    onRequestDelete(entry);
                  }}
                  className="flex w-full items-center gap-2 px-3 py-1.5 text-red-600 hover:bg-red-50 cursor-pointer"
                >
                  <Trash2 className="h-3.5 w-3.5" />
                  Delete
                </button>
              </div>
            )}
          </div>

          {isDir && isOpen && entry.children && (
            <div>
              {entry.children.length > 0 ? (
                renderTree(entry.children, depth + 1)
              ) : (
                <div
                  className="text-[11px] text-slate-400 italic py-1"
                  style={{ paddingLeft: `${26 + depth * 14}px` }}
                >
                  Empty folder
                </div>
              )}
            </div>
          )}
        </div>
      );
    });
  };

  const sidebarContent = (
    <aside className="flex h-full w-64 md:w-full shrink-0 flex-col border-r border-slate-200 bg-slate-50/90 select-none min-w-0">
      {/* Header: Root Folder Picker & Switcher */}
      <div
        ref={rootPickerRef}
        data-root-picker="true"
        className="relative border-b border-slate-200 px-2 py-2"
      >
        <div className="flex items-center gap-1">
          {onReturnHome && (
            <button
              type="button"
              onClick={() => {
                setRootPickerOpen(false);
                onCloseMobile();
                onReturnHome();
              }}
              className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg text-slate-500 hover:bg-slate-200/70 hover:text-[#0D6E52] transition-colors cursor-pointer"
              title="Home"
              aria-label="Return to Home"
            >
              <Home className="h-4 w-4" />
            </button>
          )}
          <button
            type="button"
            onClick={() => setRootPickerOpen((prev) => !prev)}
            aria-expanded={rootPickerOpen}
            aria-haspopup="menu"
            className={`flex min-w-0 flex-1 items-center justify-between gap-2 rounded-lg px-2 py-1.5 text-left transition-colors cursor-pointer ${
              rootPickerOpen ? 'bg-slate-200/80' : 'hover:bg-slate-200/60'
            }`}
            title="Switch root folder"
          >
            <div className="min-w-0 flex-1">
              <div className="flex items-center gap-1.5 text-xs font-semibold text-slate-900">
                {backend === 'local' ? (
                  <FolderOpen className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />
                ) : (
                  <HardDrive className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />
                )}
                <span className="truncate">
                  {backend === 'local' ? rootName : 'Browser Workspace'}
                </span>
              </div>
              <div className="mt-0.5 flex items-center gap-1.5 text-[11px] text-slate-500">
                <span className="truncate">
                  {backend === 'local' ? 'Local folder' : 'Stored offline'}
                </span>
                {savedRoots.length > 0 && (
                  <>
                    <span aria-hidden="true" className="text-slate-300">·</span>
                    <span className="shrink-0 tabular-nums">
                      {savedRoots.length}/{MAX_SAVED_ROOT_FOLDERS} saved
                    </span>
                  </>
                )}
              </div>
            </div>
            <ChevronDown
              className={`h-3.5 w-3.5 shrink-0 text-slate-400 transition-transform ${
                rootPickerOpen ? 'rotate-180 text-slate-600' : ''
              }`}
            />
          </button>
          <button
            type="button"
            onClick={onCloseMobile}
            className="md:hidden rounded-lg p-1.5 text-slate-500 hover:bg-slate-200 cursor-pointer shrink-0"
            aria-label="Close files"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {rootPickerOpen && (
          <div
            role="menu"
            aria-label="Root folder switcher"
            className="absolute left-2 right-2 top-full z-40 mt-1 rounded-lg border border-slate-200 bg-white py-1 shadow-lg text-xs text-slate-700"
          >
            {/* Browser Workspace */}
            <button
              type="button"
              role="menuitem"
              onClick={() => {
                setRootPickerOpen(false);
                if (backend !== 'browser') onSwitchToBrowserWorkspace();
              }}
              className={`flex w-full items-center gap-2 px-2.5 py-2 text-left transition-colors cursor-pointer ${
                backend === 'browser'
                  ? 'bg-[#ECFDF5] text-[#065F46] font-semibold'
                  : 'hover:bg-slate-100'
              }`}
            >
              <HardDrive
                className={`h-3.5 w-3.5 shrink-0 ${
                  backend === 'browser' ? 'text-[#0D6E52]' : 'text-slate-400'
                }`}
              />
              <span className="min-w-0 flex-1 truncate">Browser Workspace</span>
              {backend === 'browser' && <Check className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />}
            </button>

            {/* Saved Local Root Folders (up to 5) */}
            {(savedRoots.length > 0 || localSupported) && (
              <>
                <div className="my-1 border-t border-slate-100" />
                <div className="flex items-center justify-between px-2.5 py-1 text-[10px] font-semibold uppercase tracking-wide text-slate-400">
                  <span>Saved root folders</span>
                  <span className="tabular-nums">
                    {savedRoots.length}/{MAX_SAVED_ROOT_FOLDERS}
                  </span>
                </div>
              </>
            )}

            {savedRoots.length === 0 && localSupported && (
              <div className="px-2.5 py-1.5 text-[11px] text-slate-400">
                No local folders saved yet.
              </div>
            )}

            {savedRoots.map((folder) => {
              const isActive = backend === 'local' && activeRootId === folder.id;
              const needsRelink = !folder.handle;
              return (
                <div
                  key={folder.id}
                  className={`group flex items-center gap-1 pr-1.5 transition-colors ${
                    isActive ? 'bg-[#ECFDF5]' : 'hover:bg-slate-100'
                  }`}
                >
                  <button
                    type="button"
                    role="menuitem"
                    onClick={() => {
                      setRootPickerOpen(false);
                      if (!isActive || needsRelink) onSelectSavedRoot(folder);
                    }}
                    className={`flex min-w-0 flex-1 items-center gap-2 py-2 pl-2.5 text-left cursor-pointer ${
                      isActive ? 'text-[#065F46] font-semibold' : 'text-slate-700'
                    }`}
                    title={
                      needsRelink
                        ? `${folder.name} — click to re-link this folder`
                        : folder.name
                    }
                  >
                    {isActive ? (
                      <FolderOpen className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />
                    ) : (
                      <Folder
                        className={`h-3.5 w-3.5 shrink-0 ${
                          needsRelink ? 'text-amber-500' : 'text-slate-400'
                        }`}
                      />
                    )}
                    <span className="min-w-0 flex-1 truncate">{folder.name}</span>
                    {needsRelink ? (
                      <span className="shrink-0 text-[10px] font-medium text-amber-600">
                        Re-link
                      </span>
                    ) : (
                      isActive && <Check className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />
                    )}
                  </button>
                  <button
                    type="button"
                    onClick={(e) => {
                      e.stopPropagation();
                      onRemoveSavedRoot(folder);
                    }}
                    className="rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-600 cursor-pointer shrink-0"
                    title={`Remove “${folder.name}” from saved folders`}
                    aria-label={`Remove ${folder.name} from saved folders`}
                  >
                    <X className="h-3.5 w-3.5" />
                  </button>
                </div>
              );
            })}

            {localSupported && (
              <>
                <div className="my-1 border-t border-slate-100" />
                {isAtRootLimit ? (
                  <p className="px-2.5 py-1.5 text-[11px] leading-snug text-slate-500">
                    All {MAX_SAVED_ROOT_FOLDERS} slots used. Remove a folder above to add another.
                  </p>
                ) : (
                  <button
                    type="button"
                    role="menuitem"
                    onClick={() => {
                      setRootPickerOpen(false);
                      onConnectLocalFolder();
                    }}
                    className="flex w-full items-center gap-2 px-2.5 py-2 text-left font-medium text-[#0D6E52] hover:bg-[#ECFDF5] cursor-pointer"
                  >
                    <FolderPlus className="h-3.5 w-3.5 shrink-0" />
                    <span>Add root folder…</span>
                  </button>
                )}
              </>
            )}
          </div>
        )}
      </div>

      {/* Pending reconnect banner when browser needs user gesture after reopen */}
      {pendingReconnectName && backend !== 'local' && (
        <div className="mx-2 mt-2 rounded-lg border border-[#0D6E52]/30 bg-[#ECFDF5] p-2.5">
          <p className="text-[11px] font-medium text-[#065F46]">
            Re-open “{pendingReconnectName}”?
          </p>
          <p className="mt-0.5 text-[11px] text-emerald-800/80">
            Click once to restore local folder access.
          </p>
          <button
            type="button"
            onClick={onReconnect}
            className="mt-2 w-full rounded-md bg-[#0D6E52] px-2.5 py-1.5 text-xs font-semibold text-white hover:bg-[#0A5842] cursor-pointer"
          >
            Reconnect folder
          </button>
          <button
            type="button"
            onClick={onSwitchToBrowserWorkspace}
            className="mt-1.5 w-full rounded-md py-1 text-[11px] font-medium text-[#065F46]/80 hover:text-[#065F46] hover:bg-emerald-100/70 cursor-pointer"
          >
            Use browser workspace
          </button>
        </div>
      )}

      {/* Data Entry & SQLite Quick Launch */}
      {(onOpenDataEntry || onOpenSqlite) && (
        <div className="flex items-center gap-1.5 border-b border-slate-200/80 px-2.5 pt-2.5 pb-2">
          {onOpenDataEntry && (
            <button
              type="button"
              onClick={() => {
                if (!isDesktop) onCloseMobile();
                onOpenDataEntry();
              }}
              className="flex min-w-0 flex-1 items-center justify-center gap-1.5 rounded-lg bg-[#0D6E52] px-2.5 py-2 text-xs font-semibold text-white shadow-sm hover:bg-[#065F46] transition-colors cursor-pointer"
              title="Enter data via Table Forms or SQLite Editor"
            >
              <ListPlus className="h-3.5 w-3.5 shrink-0" />
              <span className="truncate">Data Entry</span>
            </button>
          )}
          {onOpenSqlite && (
            <button
              type="button"
              onClick={() => {
                if (!isDesktop) onCloseMobile();
                onOpenSqlite();
              }}
              className="inline-flex shrink-0 items-center justify-center gap-1.5 rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-xs font-semibold text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] transition-colors cursor-pointer"
              title="Connect SQLite database and run SQL queries"
            >
              <Database className="h-3.5 w-3.5 shrink-0" />
              <span>SQLite</span>
            </button>
          )}
        </div>
      )}

      {/* Action Row */}
      <div className="flex items-center justify-between gap-1 px-2.5 py-2 border-b border-slate-200/80">
        <div className="flex items-center gap-0.5 min-w-0">
          <button
            type="button"
            onClick={() => onRequestNewFile('')}
            className="inline-flex items-center gap-1 rounded-md px-1.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-200/70 whitespace-nowrap cursor-pointer"
            title="New spreadsheet"
          >
            <FilePlus className="h-3.5 w-3.5 shrink-0" />
            <span>New</span>
          </button>
          <button
            type="button"
            onClick={() => onRequestNewFolder('')}
            className="inline-flex items-center gap-1 rounded-md px-1.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-200/70 whitespace-nowrap cursor-pointer"
            title="New folder"
          >
            <FolderPlus className="h-3.5 w-3.5 shrink-0" />
            <span>Folder</span>
          </button>
          {onImportCsv && (
            <button
              type="button"
              onClick={() => {
                if (!isDesktop) onCloseMobile();
                onImportCsv();
              }}
              className="inline-flex items-center gap-1 rounded-md px-1.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-200/70 whitespace-nowrap cursor-pointer"
              title="Import CSV file"
            >
              <Upload className="h-3.5 w-3.5 shrink-0" />
              <span>Import</span>
            </button>
          )}
        </div>
        <button
          type="button"
          onClick={onRefresh}
          className="rounded-md p-1.5 text-slate-500 hover:bg-slate-200/70 hover:text-slate-800 shrink-0 cursor-pointer"
          title="Refresh files"
          aria-label="Refresh files"
        >
          <RefreshCw className="h-3.5 w-3.5" />
        </button>
      </div>

      {/* Tree Viewport (also root drop zone) */}
      <div
        className={`flex-1 overflow-y-auto py-2 grid-scroll transition-colors ${
          dropTarget === '__root__' ? 'bg-[#ECFDF5]/60' : ''
        }`}
        onDragOver={(e) => {
          e.preventDefault();
          if (dropTarget !== '__root__') setDropTarget('__root__');
        }}
        onDragLeave={() => {
          if (dropTarget === '__root__') setDropTarget(null);
        }}
        onDrop={(e) => handleDropOnFolder(e, '')}
      >
        {renderTree(entries)}
        <p className="mt-4 px-4 text-[11px] text-slate-400">
          Drag a file onto the left or right side to split screen, or onto a folder to organize.
        </p>
      </div>

      {/* Bottom Folder Connection Control */}
      <div className="border-t border-slate-200 p-2.5 space-y-1.5">
        {localSupported ? (
          <button
            type="button"
            onClick={() => {
              if (isAtRootLimit) setRootPickerOpen(true);
              else onConnectLocalFolder();
            }}
            className="flex w-full items-center justify-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs font-semibold text-slate-800 hover:border-[#0D6E52] hover:text-[#0D6E52] transition-colors cursor-pointer"
          >
            <FolderOpen className="h-3.5 w-3.5" />
            <span>
              {isAtRootLimit
                ? `Manage root folders (${savedRoots.length}/${MAX_SAVED_ROOT_FOLDERS})`
                : savedRoots.length === 0
                  ? 'Connect local folder'
                  : `Add root folder (${savedRoots.length}/${MAX_SAVED_ROOT_FOLDERS})`}
            </span>
          </button>
        ) : (
          <p className="text-[11px] text-slate-500 px-1 leading-snug">
            Direct disk folder sync is supported in desktop Chrome and Edge. Files save offline here and can be exported anytime.
          </p>
        )}
        {backend === 'local' && (
          <button
            type="button"
            onClick={onSwitchToBrowserWorkspace}
            className="w-full rounded-md py-1 text-[11px] font-medium text-slate-500 hover:text-slate-800 hover:bg-slate-200/60 cursor-pointer"
          >
            Use browser workspace
          </button>
        )}
      </div>
    </aside>
  );

  const sidebarMenuItems: ContextMenuItem[] = (() => {
    if (!contextMenu) return [];
    const entry = contextMenu.entry;
    const isDir = entry.type === 'directory';
    const isDb = !isDir && isSqliteFile(entry.name);
    const isSql = !isDir && isSqlFile(entry.name);
    const isSheet = !isDir && isSpreadsheetFile(entry.name);
    const out: ContextMenuItem[] = [
      { type: 'header', id: 'hdr', label: getSidebarDisplayName(entry.name, entry.type) },
    ];
    if (isDir) {
      out.push(
        {
          id: 'new-file',
          label: 'New file here',
          icon: <FilePlus className="h-3.5 w-3.5" />,
          onSelect: () => {
            setExpanded((prev) => new Set(prev).add(entry.path));
            onRequestNewFile(entry.path);
          },
        },
        {
          id: 'new-folder',
          label: 'New folder here',
          icon: <FolderPlus className="h-3.5 w-3.5" />,
          onSelect: () => {
            setExpanded((prev) => new Set(prev).add(entry.path));
            onRequestNewFolder(entry.path);
          },
        },
        { type: 'separator', id: 'sep-dir' },
      );
    } else if (isSheet || isDb || isSql) {
      out.push({
        id: 'open',
        label: isSql ? 'Open in SQL IDE' : 'Open',
        icon: isDb ? (
          <Database className="h-3.5 w-3.5" />
        ) : isSql ? (
          <FileCode2 className="h-3.5 w-3.5" />
        ) : (
          <FileSpreadsheet className="h-3.5 w-3.5" />
        ),
        onSelect: () => {
          onOpenFile(entry);
          if (!isDesktop) onCloseMobile();
        },
      });
      if ((isSheet || isSql) && onOpenSplit) {
        out.push(
          {
            id: 'split-left',
            label: 'Split left',
            icon: <PanelLeft className="h-3.5 w-3.5" />,
            onSelect: () => {
              onOpenSplit(entry, 'left');
              if (!isDesktop) onCloseMobile();
            },
          },
          {
            id: 'split-right',
            label: 'Split right',
            icon: <PanelRight className="h-3.5 w-3.5" />,
            onSelect: () => {
              onOpenSplit(entry, 'right');
              if (!isDesktop) onCloseMobile();
            },
          },
        );
        if (
          Boolean(secondaryFilePath) &&
          secondaryFilePath === entry.path &&
          onCloseSplit
        ) {
          out.push({
            id: 'close-split',
            label: 'Close split view',
            icon: <X className="h-3.5 w-3.5" />,
            danger: true,
            onSelect: () => onCloseSplit(),
          });
        }
      }
      if (isSheet) {
        out.push({
          id: 'copy-link',
          label: 'Copy link',
          icon: <Link2 className="h-3.5 w-3.5" />,
          onSelect: () => onCopyLink(entry),
        });
      }
      out.push({ type: 'separator', id: 'sep-open' });
    }
    out.push(
      {
        id: 'move',
        label: 'Move to…',
        icon: <FolderInput className="h-3.5 w-3.5" />,
        onSelect: () => onRequestMove(entry),
      },
      {
        id: 'rename',
        label: 'Rename',
        icon: <Pencil className="h-3.5 w-3.5" />,
        onSelect: () => onRequestRename(entry),
      },
      { type: 'separator', id: 'sep-del' },
      {
        id: 'delete',
        label: 'Delete',
        icon: <Trash2 className="h-3.5 w-3.5" />,
        danger: true,
        onSelect: () => onRequestDelete(entry),
      },
    );
    return out;
  })();

  const contextMenuEl = contextMenu ? (
    <ContextMenu
      x={contextMenu.x}
      y={contextMenu.y}
      items={sidebarMenuItems}
      onClose={() => setContextMenu(null)}
    />
  ) : null;

  if (isDesktop) {
    return (
      <>
        <div
          className={`relative flex h-full shrink-0 ${
            open ? '' : 'w-0 overflow-hidden'
          } ${sidebarResizing ? 'select-none' : 'transition-[width] duration-150'}`}
          style={open ? { width: desktopWidth } : undefined}
        >
          {sidebarContent}
          {open && (
            <div
              role="separator"
              aria-orientation="vertical"
              aria-label="Resize sidebar"
              aria-valuemin={180}
              aria-valuemax={480}
              aria-valuenow={desktopWidth}
              title="Drag to resize sidebar · Double-click to reset"
              onPointerDown={(e) => {
                e.preventDefault();
                resizeStartRef.current = { startX: e.clientX, startW: desktopWidth };
                setSidebarResizing(true);
              }}
              onDoubleClick={() => {
                setDesktopWidth(256);
                try {
                  window.localStorage.setItem('foliosheets-sidebar-width', '256');
                } catch {
                  // Ignore storage errors
                }
              }}
              className={`absolute -right-[3px] top-0 bottom-0 z-20 w-1.5 cursor-col-resize transition-colors ${
                sidebarResizing ? 'bg-[#0D6E52]/55' : 'hover:bg-[#0D6E52]/30'
              }`}
            />
          )}
        </div>
        {contextMenuEl}
      </>
    );
  }

  return open ? (
    <>
      <div className="fixed inset-0 z-40 flex">
        <div className="fixed inset-0 bg-slate-900/40 backdrop-blur-[1px]" onClick={onCloseMobile} />
        <div className="relative z-10 h-full shadow-2xl">{sidebarContent}</div>
      </div>
      {contextMenuEl}
    </>
  ) : null;
});
