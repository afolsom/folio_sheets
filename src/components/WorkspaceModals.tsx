import { Folder, FileSpreadsheet, FileText, X } from 'lucide-react';
import React, { useEffect, useState } from 'react';
import type { WorkspaceEntry } from '../spreadsheet/types';
import { baseNameOf, collectAllFolders, parentDirOf } from '../storage/fileSystem';

export type ModalState =
  | { type: 'none' }
  | { type: 'new-file'; parentDir: string }
  | { type: 'new-folder'; parentDir: string }
  | { type: 'move'; entry: WorkspaceEntry }
  | { type: 'rename'; entry: WorkspaceEntry }
  | { type: 'delete'; entry: WorkspaceEntry }
  | { type: 'export-csv' }
  | { type: 'find-replace' }
  | { type: 'import-options'; fileName: string; rowCount: number; content: string; delimiter: string };

interface WorkspaceModalsProps {
  modal: ModalState;
  entries: WorkspaceEntry[];
  onClose: () => void;
  onCreateFile: (parentDir: string, name: string, fileType: 'workbook' | 'csv') => void;
  onCreateFolder: (parentDir: string, name: string) => void;
  onMoveEntry: (entry: WorkspaceEntry, destDir: string) => void;
  onRenameEntry: (entry: WorkspaceEntry, newName: string) => void;
  onDeleteEntry: (entry: WorkspaceEntry) => void;
  onExportCsv: (useFormulas: boolean) => void;
  onFindNext: (query: string) => boolean;
  onReplaceAll: (query: string, replacement: string) => number;
  onImportCsvChoice: (mode: 'replace-sheet' | 'new-sheet' | 'new-file', fileName: string, content: string, delimiter: string) => void;
}

export const WorkspaceModals: React.FC<WorkspaceModalsProps> = ({
  modal,
  entries,
  onClose,
  onCreateFile,
  onCreateFolder,
  onMoveEntry,
  onRenameEntry,
  onDeleteEntry,
  onExportCsv,
  onFindNext,
  onReplaceAll,
  onImportCsvChoice,
}) => {
  const [name, setName] = useState('');
  const [fileType, setFileType] = useState<'workbook' | 'csv'>('workbook');
  const [destDir, setDestDir] = useState('');
  const [findQuery, setFindQuery] = useState('');
  const [replaceText, setReplaceText] = useState('');
  const [findStatus, setFindStatus] = useState('');

  useEffect(() => {
    if (modal.type === 'new-file') {
      setName('Untitled');
      setFileType('workbook');
      setDestDir(modal.parentDir);
    } else if (modal.type === 'new-folder') {
      setName('');
      setDestDir(modal.parentDir);
    } else if (modal.type === 'move') {
      setDestDir(parentDirOf(modal.entry.path));
    } else if (modal.type === 'rename') {
      setName(modal.entry.name);
    } else if (modal.type === 'find-replace') {
      setFindStatus('');
    }
  }, [modal]);

  if (modal.type === 'none') return null;

  const folders = collectAllFolders(entries);

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 backdrop-blur-[2px] p-4"
      onClick={onClose}
    >
      <div
        className="w-full max-w-md rounded-xl bg-white p-5 shadow-xl border border-slate-200"
        onClick={(e) => e.stopPropagation()}
      >
        {/* NEW FILE */}
        {modal.type === 'new-file' && (
          <form
            onSubmit={(e) => {
              e.preventDefault();
              if (!name.trim()) return;
              onCreateFile(destDir, name.trim(), fileType);
              onClose();
            }}
          >
            <div className="flex items-center justify-between mb-4">
              <h3 className="text-base font-semibold text-slate-900">New spreadsheet</h3>
              <button type="button" onClick={onClose} className="p-1 rounded hover:bg-slate-100 text-slate-400 cursor-pointer">
                <X className="h-4 w-4" />
              </button>
            </div>
            <div className="space-y-4">
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1.5">File name</label>
                <input
                  autoFocus
                  value={name}
                  onChange={(e) => setName(e.target.value)}
                  className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-2 focus:ring-[#0D6E52]/20"
                  placeholder="e.g. Q2 Expenses"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1.5">Format</label>
                <div className="grid grid-cols-2 gap-2">
                  <button
                    type="button"
                    onClick={() => setFileType('workbook')}
                    className={`flex items-start gap-2.5 rounded-lg border p-3 text-left transition-colors cursor-pointer ${
                      fileType === 'workbook'
                        ? 'border-[#0D6E52] bg-[#ECFDF5] text-[#065F46]'
                        : 'border-slate-200 hover:border-slate-300 text-slate-700'
                    }`}
                  >
                    <FileSpreadsheet className="h-4 w-4 mt-0.5 shrink-0" />
                    <div>
                      <div className="text-xs font-semibold">Workbook</div>
                      <div className="text-[11px] opacity-80">Formulas, styles & tabs</div>
                    </div>
                  </button>
                  <button
                    type="button"
                    onClick={() => setFileType('csv')}
                    className={`flex items-start gap-2.5 rounded-lg border p-3 text-left transition-colors cursor-pointer ${
                      fileType === 'csv'
                        ? 'border-[#0D6E52] bg-[#ECFDF5] text-[#065F46]'
                        : 'border-slate-200 hover:border-slate-300 text-slate-700'
                    }`}
                  >
                    <FileText className="h-4 w-4 mt-0.5 shrink-0" />
                    <div>
                      <div className="text-xs font-semibold">CSV file</div>
                      <div className="text-[11px] opacity-80">Plain universal table</div>
                    </div>
                  </button>
                </div>
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1.5">Location</label>
                <select
                  value={destDir}
                  onChange={(e) => setDestDir(e.target.value)}
                  className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm text-slate-900 bg-white focus:border-[#0D6E52] focus:outline-none"
                >
                  {folders.map((f) => (
                    <option key={f.path || '__root'} value={f.path}>
                      {'\u00A0'.repeat(f.depth * 3)}{f.path ? f.path : 'Root folder'}
                    </option>
                  ))}
                </select>
              </div>
            </div>
            <div className="mt-5 flex justify-end gap-2">
              <button type="button" onClick={onClose} className="rounded-lg px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-100 cursor-pointer">
                Cancel
              </button>
              <button type="submit" className="rounded-lg bg-[#0D6E52] px-4 py-2 text-xs font-semibold text-white hover:bg-[#0A5842] cursor-pointer">
                Create file
              </button>
            </div>
          </form>
        )}

        {/* NEW FOLDER */}
        {modal.type === 'new-folder' && (
          <form
            onSubmit={(e) => {
              e.preventDefault();
              if (!name.trim()) return;
              onCreateFolder(destDir, name.trim());
              onClose();
            }}
          >
            <div className="flex items-center justify-between mb-4">
              <h3 className="text-base font-semibold text-slate-900">New folder</h3>
              <button type="button" onClick={onClose} className="p-1 rounded hover:bg-slate-100 text-slate-400 cursor-pointer">
                <X className="h-4 w-4" />
              </button>
            </div>
            <div className="space-y-4">
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1.5">Folder name</label>
                <input
                  autoFocus
                  value={name}
                  onChange={(e) => setName(e.target.value)}
                  className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-2 focus:ring-[#0D6E52]/20"
                  placeholder="e.g. 2026 Budgets"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1.5">Inside folder</label>
                <select
                  value={destDir}
                  onChange={(e) => setDestDir(e.target.value)}
                  className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm text-slate-900 bg-white focus:border-[#0D6E52] focus:outline-none"
                >
                  {folders.map((f) => (
                    <option key={f.path || '__root'} value={f.path}>
                      {'\u00A0'.repeat(f.depth * 3)}{f.path ? f.path : 'Root folder'}
                    </option>
                  ))}
                </select>
              </div>
            </div>
            <div className="mt-5 flex justify-end gap-2">
              <button type="button" onClick={onClose} className="rounded-lg px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-100 cursor-pointer">
                Cancel
              </button>
              <button type="submit" className="rounded-lg bg-[#0D6E52] px-4 py-2 text-xs font-semibold text-white hover:bg-[#0A5842] cursor-pointer">
                Create folder
              </button>
            </div>
          </form>
        )}

        {/* MOVE ENTRY */}
        {modal.type === 'move' && (
          <div>
            <div className="flex items-center justify-between mb-3">
              <h3 className="text-base font-semibold text-slate-900">Move “{modal.entry.name}”</h3>
              <button type="button" onClick={onClose} className="p-1 rounded hover:bg-slate-100 text-slate-400 cursor-pointer">
                <X className="h-4 w-4" />
              </button>
            </div>
            <p className="text-xs text-slate-500 mb-3">Select a destination folder:</p>
            <div className="max-h-60 overflow-y-auto rounded-lg border border-slate-200 divide-y divide-slate-100">
              {folders
                .filter((f) => {
                  if (modal.entry.type === 'directory') {
                    return f.path !== modal.entry.path && !f.path.startsWith(`${modal.entry.path}/`);
                  }
                  return true;
                })
                .map((f) => {
                  const selected = destDir === f.path;
                  return (
                    <button
                      key={f.path || '__root'}
                      type="button"
                      onClick={() => setDestDir(f.path)}
                      className={`w-full flex items-center gap-2 px-3 py-2.5 text-left text-sm transition-colors cursor-pointer ${
                        selected ? 'bg-[#ECFDF5] text-[#065F46] font-medium' : 'text-slate-700 hover:bg-slate-50'
                      }`}
                      style={{ paddingLeft: `${12 + f.depth * 16}px` }}
                    >
                      <Folder className={`h-4 w-4 shrink-0 ${selected ? 'text-[#0D6E52]' : 'text-slate-400'}`} />
                      <span className="truncate">{f.label}</span>
                    </button>
                  );
                })}
            </div>
            <div className="mt-5 flex justify-end gap-2">
              <button type="button" onClick={onClose} className="rounded-lg px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-100 cursor-pointer">
                Cancel
              </button>
              <button
                type="button"
                onClick={() => {
                  onMoveEntry(modal.entry, destDir);
                  onClose();
                }}
                className="rounded-lg bg-[#0D6E52] px-4 py-2 text-xs font-semibold text-white hover:bg-[#0A5842] cursor-pointer"
              >
                Move here
              </button>
            </div>
          </div>
        )}

        {/* RENAME ENTRY */}
        {modal.type === 'rename' && (
          <form
            onSubmit={(e) => {
              e.preventDefault();
              if (!name.trim() || name.trim() === baseNameOf(modal.entry.path)) {
                onClose();
                return;
              }
              onRenameEntry(modal.entry, name.trim());
              onClose();
            }}
          >
            <div className="flex items-center justify-between mb-4">
              <h3 className="text-base font-semibold text-slate-900">
                Rename {modal.entry.type === 'directory' ? 'folder' : 'file'}
              </h3>
              <button type="button" onClick={onClose} className="p-1 rounded hover:bg-slate-100 text-slate-400 cursor-pointer">
                <X className="h-4 w-4" />
              </button>
            </div>
            <input
              autoFocus
              value={name}
              onChange={(e) => setName(e.target.value)}
              className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-2 focus:ring-[#0D6E52]/20"
            />
            <div className="mt-5 flex justify-end gap-2">
              <button type="button" onClick={onClose} className="rounded-lg px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-100 cursor-pointer">
                Cancel
              </button>
              <button type="submit" className="rounded-lg bg-[#0D6E52] px-4 py-2 text-xs font-semibold text-white hover:bg-[#0A5842] cursor-pointer">
                Save name
              </button>
            </div>
          </form>
        )}

        {/* DELETE CONFIRM */}
        {modal.type === 'delete' && (
          <div>
            <div className="flex items-center justify-between mb-3">
              <h3 className="text-base font-semibold text-slate-900">
                Delete {modal.entry.type === 'directory' ? 'folder' : 'file'}?
              </h3>
              <button type="button" onClick={onClose} className="p-1 rounded hover:bg-slate-100 text-slate-400 cursor-pointer">
                <X className="h-4 w-4" />
              </button>
            </div>
            <p className="text-sm text-slate-600">
              <span className="font-semibold text-slate-900">{modal.entry.name}</span>
              {modal.entry.type === 'directory' ? ' and all files inside it ' : ' '}
              will be permanently removed from this folder.
            </p>
            <div className="mt-5 flex justify-end gap-2">
              <button type="button" onClick={onClose} className="rounded-lg px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-100 cursor-pointer">
                Cancel
              </button>
              <button
                type="button"
                onClick={() => {
                  onDeleteEntry(modal.entry);
                  onClose();
                }}
                className="rounded-lg bg-red-600 px-4 py-2 text-xs font-semibold text-white hover:bg-red-700 cursor-pointer"
              >
                Delete
              </button>
            </div>
          </div>
        )}

        {/* EXPORT CSV */}
        {modal.type === 'export-csv' && (
          <div>
            <div className="flex items-center justify-between mb-3">
              <h3 className="text-base font-semibold text-slate-900">Export active sheet as CSV</h3>
              <button type="button" onClick={onClose} className="p-1 rounded hover:bg-slate-100 text-slate-400 cursor-pointer">
                <X className="h-4 w-4" />
              </button>
            </div>
            <p className="text-sm text-slate-600 mb-4">
              Choose whether to export calculated values or raw formula text.
            </p>
            <div className="grid grid-cols-1 gap-2">
              <button
                type="button"
                onClick={() => {
                  onExportCsv(false);
                  onClose();
                }}
                className="w-full rounded-lg border border-slate-200 px-4 py-3 text-left hover:border-[#0D6E52] hover:bg-[#ECFDF5] transition-colors cursor-pointer"
              >
                <div className="text-sm font-semibold text-slate-900">Calculated values (Recommended)</div>
                <div className="text-xs text-slate-500">Exports displayed numbers and text for Excel, Numbers, or Sheets.</div>
              </button>
              <button
                type="button"
                onClick={() => {
                  onExportCsv(true);
                  onClose();
                }}
                className="w-full rounded-lg border border-slate-200 px-4 py-3 text-left hover:border-[#0D6E52] hover:bg-[#ECFDF5] transition-colors cursor-pointer"
              >
                <div className="text-sm font-semibold text-slate-900">Raw formulas</div>
                <div className="text-xs text-slate-500">Keeps formulas like =SUM(C2:C8) as text in the CSV file.</div>
              </button>
            </div>
          </div>
        )}

        {/* IMPORT CSV OPTIONS */}
        {modal.type === 'import-options' && (
          <div>
            <div className="flex items-center justify-between mb-3">
              <h3 className="text-base font-semibold text-slate-900">Import “{modal.fileName}”</h3>
              <button type="button" onClick={onClose} className="p-1 rounded hover:bg-slate-100 text-slate-400 cursor-pointer">
                <X className="h-4 w-4" />
              </button>
            </div>
            <p className="text-sm text-slate-600 mb-4">
              Found {modal.rowCount} rows. How would you like to open it?
            </p>
            <div className="space-y-2">
              <button
                type="button"
                onClick={() => {
                  onImportCsvChoice('new-file', modal.fileName, modal.content, modal.delimiter);
                  onClose();
                }}
                className="w-full rounded-lg border border-slate-200 px-4 py-2.5 text-left hover:border-[#0D6E52] hover:bg-[#ECFDF5] cursor-pointer"
              >
                <div className="text-sm font-semibold text-slate-900">Save as new file in current folder</div>
                <div className="text-xs text-slate-500">Adds {modal.fileName} to your file list and opens it.</div>
              </button>
              <button
                type="button"
                onClick={() => {
                  onImportCsvChoice('new-sheet', modal.fileName, modal.content, modal.delimiter);
                  onClose();
                }}
                className="w-full rounded-lg border border-slate-200 px-4 py-2.5 text-left hover:border-[#0D6E52] hover:bg-[#ECFDF5] cursor-pointer"
              >
                <div className="text-sm font-semibold text-slate-900">Add as a new sheet tab</div>
                <div className="text-xs text-slate-500">Keeps your current sheet intact inside this workbook.</div>
              </button>
              <button
                type="button"
                onClick={() => {
                  onImportCsvChoice('replace-sheet', modal.fileName, modal.content, modal.delimiter);
                  onClose();
                }}
                className="w-full rounded-lg border border-slate-200 px-4 py-2.5 text-left hover:border-red-300 hover:bg-red-50 cursor-pointer"
              >
                <div className="text-sm font-semibold text-slate-900">Replace active sheet contents</div>
                <div className="text-xs text-slate-500">Overwrites cells on the currently open tab.</div>
              </button>
            </div>
          </div>
        )}

        {/* FIND & REPLACE */}
        {modal.type === 'find-replace' && (
          <div>
            <div className="flex items-center justify-between mb-4">
              <h3 className="text-base font-semibold text-slate-900">Find and replace</h3>
              <button type="button" onClick={onClose} className="p-1 rounded hover:bg-slate-100 text-slate-400 cursor-pointer">
                <X className="h-4 w-4" />
              </button>
            </div>
            <div className="space-y-3">
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">Find</label>
                <input
                  autoFocus
                  value={findQuery}
                  onChange={(e) => setFindQuery(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter' && findQuery) {
                      const found = onFindNext(findQuery);
                      setFindStatus(found ? 'Jumped to next match' : 'No matching cells found');
                    }
                  }}
                  className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm focus:border-[#0D6E52] focus:outline-none"
                  placeholder="Text or value..."
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">Replace with</label>
                <input
                  value={replaceText}
                  onChange={(e) => setReplaceText(e.target.value)}
                  className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm focus:border-[#0D6E52] focus:outline-none"
                  placeholder="Replacement text..."
                />
              </div>
              {findStatus && <p className="text-xs text-slate-600">{findStatus}</p>}
            </div>
            <div className="mt-5 flex justify-end gap-2">
              <button
                type="button"
                disabled={!findQuery}
                onClick={() => {
                  const found = onFindNext(findQuery);
                  setFindStatus(found ? 'Jumped to next match' : 'No matching cells found');
                }}
                className="rounded-lg border border-slate-300 px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 cursor-pointer"
              >
                Find next
              </button>
              <button
                type="button"
                disabled={!findQuery}
                onClick={() => {
                  const count = onReplaceAll(findQuery, replaceText);
                  setFindStatus(count > 0 ? `Replaced ${count} cell${count === 1 ? '' : 's'}` : 'No matches replaced');
                }}
                className="rounded-lg bg-[#0D6E52] px-4 py-2 text-xs font-semibold text-white hover:bg-[#0A5842] disabled:opacity-40 cursor-pointer"
              >
                Replace all
              </button>
            </div>
          </div>
        )}
      </div>
    </div>
  );
};
