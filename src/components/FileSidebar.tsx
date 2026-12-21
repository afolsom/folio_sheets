import {
  ChevronDown,
  ChevronRight,
  Database,
  FilePlus,
  FileSpreadsheet,
  FileText,
  Folder,
  FolderInput,
  FolderOpen,
  FolderPlus,
  HardDrive,
  Link2,
  MoreHorizontal,
  PanelLeft,
  PanelRight,
  Pencil,
  RefreshCw,
  Trash2,
  X,
} from 'lucide-react';
import React, { useEffect, useRef, useState } from 'react';
import type { StorageBackend, WorkspaceEntry } from '../spreadsheet/types';
import { isSpreadsheetFile, isSqliteFile, supportsLocalFolderAccess } from '../storage/fileSystem';

interface FileSidebarProps {
  open: boolean;
  onCloseMobile: () => void;
  backend: StorageBackend;
  rootName: string;
  entries: WorkspaceEntry[];
  activeFilePath: string | null;
  secondaryFilePath?: string | null;
  secondarySide?: 'left' | 'right';
  pendingReconnectName: string | null;
  onReconnect: () => void;
  onConnectLocalFolder: () => void;
  onSwitchToBrowserWorkspace: () => void;
  onRefresh: () => void;
  onOpenFile: (entry: WorkspaceEntry) => void;
  onOpenSplit?: (entry: WorkspaceEntry, side: 'left' | 'right') => void;
  onDragFileStart?: (entry: WorkspaceEntry) => void;
  onDragFileEnd?: () => void;
  onRequestNewFile: (parentDir: string) => void;
  onRequestNewFolder: (parentDir: string) => void;
  onRequestMove: (entry: WorkspaceEntry) => void;
  onRequestRename: (entry: WorkspaceEntry) => void;
  onRequestDelete: (entry: WorkspaceEntry) => void;
  onCopyLink: (entry: WorkspaceEntry) => void;
  onDragMove: (srcPath: string, destDir: string) => void;
}

export const FileSidebar: React.FC<FileSidebarProps> = ({
  open,
  onCloseMobile,
  backend,
  rootName,
  entries,
  activeFilePath,
  secondaryFilePath,
  secondarySide,
  pendingReconnectName,
  onReconnect,
  onConnectLocalFolder,
  onSwitchToBrowserWorkspace,
  onRefresh,
  onOpenFile,
  onOpenSplit,
  onDragFileStart,
  onDragFileEnd,
  onRequestNewFile,
  onRequestNewFolder,
  onRequestMove,
  onRequestRename,
  onRequestDelete,
  onCopyLink,
  onDragMove,
}) => {
  const [expanded, setExpanded] = useState<Set<string>>(() => new Set(['Templates']));
  const [menuPath, setMenuPath] = useState<string | null>(null);
  const [dropTarget, setDropTarget] = useState<string | null>(null);
  const menuRef = useRef<HTMLDivElement>(null);
  const localSupported = supportsLocalFolderAccess();

  useEffect(() => {
    const handleOutside = (e: MouseEvent) => {
      if (menuRef.current && !menuRef.current.contains(e.target as Node)) {
        setMenuPath(null);
      }
    };
    if (menuPath) {
      document.addEventListener('mousedown', handleOutside);
      return () => document.removeEventListener('mousedown', handleOutside);
    }
  }, [menuPath]);

  const toggleFolder = (path: string) => {
    setExpanded((prev) => {
      const next = new Set(prev);
      if (next.has(path)) next.delete(path);
      else next.add(path);
      return next;
    });
  };

  const handleDragStart = (e: React.DragEvent, entry: WorkspaceEntry) => {
    e.dataTransfer.setData('text/ledgergrid-path', entry.path);
    e.dataTransfer.effectAllowed = 'move';
    if (entry.type !== 'directory' && isSpreadsheetFile(entry.name)) {
      onDragFileStart?.(entry);
    }
  };

  const handleDragEnd = () => {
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
      const isSupported = isDir || isSpreadsheetFile(entry.name) || isDb;
      const isMenuOpen = menuPath === entry.path;
      const isDropOver = dropTarget === entry.path;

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
                  onCloseMobile();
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
                  ) : entry.kind === 'workbook' ? (
                    <FileSpreadsheet className={`h-4 w-4 shrink-0 ${isActive ? 'text-[#0D6E52]' : 'text-emerald-600'}`} />
                  ) : (
                    <FileText className={`h-4 w-4 shrink-0 ${isSupported ? 'text-slate-500' : 'text-slate-300'}`} />
                  )}
                </>
              )}
              <span className="truncate">{entry.name}</span>
              {isSecondary && secondarySide && (
                <span
                  className="ml-auto shrink-0 text-[10px] font-semibold uppercase tracking-wide text-slate-400"
                  aria-label={`Open in ${secondarySide} pane`}
                >
                  {secondarySide === 'left' ? 'L' : 'R'}
                </span>
              )}
            </button>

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
              aria-label={`Actions for ${entry.name}`}
            >
              <MoreHorizontal className="h-3.5 w-3.5" />
            </button>

            {isMenuOpen && (
              <div
                ref={menuRef}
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
                {!isDir && isSpreadsheetFile(entry.name) && (
                  <>
                    {onOpenSplit && (
                      <>
                        <button
                          type="button"
                          onClick={() => {
                            setMenuPath(null);
                            onOpenSplit(entry, 'left');
                            onCloseMobile();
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
                            onCloseMobile();
                          }}
                          className="flex w-full items-center gap-2 px-3 py-1.5 hover:bg-slate-100 cursor-pointer"
                        >
                          <PanelRight className="h-3.5 w-3.5 text-slate-500" />
                          Split right
                        </button>
                        <div className="my-1 border-t border-slate-100" />
                      </>
                    )}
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
    <aside className="flex h-full w-64 shrink-0 flex-col border-r border-slate-200 bg-slate-50/90 select-none">
      {/* Header */}
      <div className="flex items-center justify-between px-3 py-2.5 border-b border-slate-200">
        <div className="min-w-0">
          <div className="flex items-center gap-1.5 text-xs font-semibold text-slate-900 truncate">
            <HardDrive className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />
            <span className="truncate">{backend === 'local' ? rootName : 'Browser Workspace'}</span>
          </div>
          <div className="text-[11px] text-slate-500 truncate mt-0.5">
            {backend === 'local' ? 'Local folder connected' : 'Stored offline in browser'}
          </div>
        </div>
        <button
          type="button"
          onClick={onCloseMobile}
          className="md:hidden rounded-lg p-1.5 text-slate-500 hover:bg-slate-200 cursor-pointer"
          aria-label="Close files"
        >
          <X className="h-4 w-4" />
        </button>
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

      {/* Action Row */}
      <div className="flex items-center justify-between px-2.5 py-2 border-b border-slate-200/80">
        <div className="flex items-center gap-1">
          <button
            type="button"
            onClick={() => onRequestNewFile('')}
            className="inline-flex items-center gap-1 rounded-md px-2 py-1 text-xs font-medium text-slate-700 hover:bg-slate-200/70 cursor-pointer"
            title="New spreadsheet"
          >
            <FilePlus className="h-3.5 w-3.5" />
            <span>New</span>
          </button>
          <button
            type="button"
            onClick={() => onRequestNewFolder('')}
            className="inline-flex items-center gap-1 rounded-md px-2 py-1 text-xs font-medium text-slate-700 hover:bg-slate-200/70 cursor-pointer"
            title="New folder"
          >
            <FolderPlus className="h-3.5 w-3.5" />
            <span>Folder</span>
          </button>
        </div>
        <button
          type="button"
          onClick={onRefresh}
          className="rounded-md p-1.5 text-slate-500 hover:bg-slate-200/70 hover:text-slate-800 cursor-pointer"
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
            onClick={onConnectLocalFolder}
            className="flex w-full items-center justify-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs font-semibold text-slate-800 hover:border-[#0D6E52] hover:text-[#0D6E52] transition-colors cursor-pointer"
          >
            <FolderOpen className="h-3.5 w-3.5" />
            <span>{backend === 'local' ? 'Switch local folder' : 'Connect local folder'}</span>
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

  return (
    <>
      {/* Desktop sidebar */}
      <div className={`hidden md:flex h-full transition-all ${open ? 'w-64' : 'w-0 overflow-hidden'}`}>
        {sidebarContent}
      </div>

      {/* Mobile slide-over drawer */}
      {open && (
        <div className="fixed inset-0 z-40 flex md:hidden">
          <div className="fixed inset-0 bg-slate-900/40 backdrop-blur-[1px]" onClick={onCloseMobile} />
          <div className="relative z-10 h-full shadow-2xl">{sidebarContent}</div>
        </div>
      )}
    </>
  );
};
