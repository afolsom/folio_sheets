import { Keyboard, X } from 'lucide-react';
import React, { useEffect } from 'react';

interface ShortcutItem {
  keys: string[];
  label: string;
}

interface ShortcutGroup {
  title: string;
  items: ShortcutItem[];
}

export const SHORTCUT_GROUPS: ShortcutGroup[] = [
  {
    title: 'Navigation & Selection',
    items: [
      { keys: ['Arrow'], label: 'Move one cell' },
      { keys: ['Shift', 'Arrow'], label: 'Extend selection by one cell' },
      { keys: ['Ctrl', 'Arrow'], label: 'Jump to edge of values' },
      { keys: ['Ctrl', 'Shift', 'Arrow'], label: 'Select values until empty cell' },
      { keys: ['Ctrl', 'A'], label: 'Select region (press twice for sheet)' },
      { keys: ['Ctrl', 'Space'], label: 'Select entire column(s)' },
      { keys: ['Shift', 'Space'], label: 'Select entire row(s)' },
      { keys: ['Home'], label: 'Start of current row' },
      { keys: ['End'], label: 'Last filled cell in row' },
      { keys: ['Ctrl', 'Home'], label: 'Jump to cell A1' },
      { keys: ['Ctrl', 'End'], label: 'Jump to bottom-right used cell' },
      { keys: ['PgUp / PgDn'], label: 'Scroll 15 rows (Shift extends)' },
      { keys: ['Ctrl', 'PgUp / PgDn'], label: 'Switch sheet tabs' },
      { keys: ['Tab'], label: 'Move right (Shift moves left)' },
    ],
  },
  {
    title: 'Editing & Data Entry',
    items: [
      { keys: ['Enter', 'F2'], label: 'Edit active cell' },
      { keys: ['Esc'], label: 'Cancel edit or close dialog' },
      { keys: ['Delete'], label: 'Clear selected cells' },
      { keys: ['Ctrl', 'D'], label: 'Fill down' },
      { keys: ['Ctrl', 'R'], label: 'Fill right' },
      { keys: ['Ctrl', ';'], label: 'Insert today’s date' },
      { keys: ['Ctrl', 'Shift', ';'], label: 'Insert current time' },
    ],
  },
  {
    title: 'Clipboard & History',
    items: [
      { keys: ['Ctrl', 'C'], label: 'Copy selection' },
      { keys: ['Ctrl', 'X'], label: 'Cut selection' },
      { keys: ['Ctrl', 'V'], label: 'Paste at active cell' },
      { keys: ['Ctrl', 'Z'], label: 'Undo' },
      { keys: ['Ctrl', 'Y'], label: 'Redo (or Ctrl + Shift + Z)' },
    ],
  },
  {
    title: 'Formatting & Tools',
    items: [
      { keys: ['Ctrl', 'B'], label: 'Bold' },
      { keys: ['Ctrl', 'I'], label: 'Italic' },
      { keys: ['Ctrl', 'U'], label: 'Underline' },
      { keys: ['Ctrl', 'Shift', '1'], label: 'Number format' },
      { keys: ['Ctrl', 'Shift', '4'], label: 'Currency format' },
      { keys: ['Ctrl', 'Shift', '5'], label: 'Percent format' },
      { keys: ['Ctrl', 'K'], label: 'Insert or edit cell link' },
      { keys: ['Ctrl', 'Shift', 'M'], label: 'Add or view cell comment' },
      { keys: ['Ctrl', 'F'], label: 'Find and replace' },
      { keys: ['Ctrl', 'H'], label: 'Find and replace (alternate)' },
      { keys: ['Ctrl', 'S'], label: 'Save workbook' },
      { keys: ['Ctrl', 'Shift', 'S'], label: 'Save as (copy or convert)' },
      { keys: ['Ctrl', '/'], label: 'Open shortcuts documentation' },
    ],
  },
  {
    title: 'SQL IDE (.sql Files)',
    items: [
      { keys: ['Ctrl', 'Enter'], label: 'Run selection or query at cursor' },
      { keys: ['Ctrl', 'Shift', 'Enter'], label: 'Run all statements in script' },
      { keys: ['Ctrl', 'Space'], label: 'Trigger SQL autocomplete' },
      { keys: ['Ctrl', '/'], label: 'Toggle line comment' },
      { keys: ['Ctrl', 'Shift', 'F'], label: 'Format SQL query' },
      { keys: ['Ctrl', 'F'], label: 'Find in SQL editor' },
      { keys: ['Ctrl', 'H'], label: 'Find and replace in SQL editor' },
      { keys: ['Ctrl', 'D'], label: 'Duplicate current line' },
      { keys: ['Alt', 'ArrowUp / Down'], label: 'Move current line up or down' },
      { keys: ['Ctrl', 'S'], label: 'Save active .sql file' },
    ],
  },
];

export const KeyboardShortcutsContent: React.FC = () => (
  <div className="space-y-4">
    <p className="text-xs text-slate-500">
      On macOS, use <kbd className="rounded border border-slate-200 bg-slate-100 px-1 py-0.5 font-mono text-[10px] font-medium text-slate-700">Cmd</kbd> in place of{' '}
      <kbd className="rounded border border-slate-200 bg-slate-100 px-1 py-0.5 font-mono text-[10px] font-medium text-slate-700">Ctrl</kbd>{' '}
      (except <kbd className="rounded border border-slate-200 bg-slate-100 px-1 py-0.5 font-mono text-[10px] font-medium text-slate-700">Ctrl + Space</kbd> for columns).
    </p>
    <div className="grid grid-cols-1 md:grid-cols-2 gap-x-8 gap-y-6">
      {SHORTCUT_GROUPS.map((group) => (
        <section key={group.title}>
          <h3 className="mb-2.5 text-xs font-semibold text-[#0D6E52] border-b border-slate-100 pb-1.5">
            {group.title}
          </h3>
          <ul className="divide-y divide-slate-100">
            {group.items.map((item) => (
              <li
                key={`${group.title}-${item.label}`}
                className="flex items-center justify-between gap-3 py-1.5 text-xs"
              >
                <span className="text-slate-700">{item.label}</span>
                <span className="flex items-center gap-1 shrink-0">
                  {item.keys.map((k, idx) => (
                    <React.Fragment key={`${k}-${idx}`}>
                      {idx > 0 && <span className="text-[10px] text-slate-400">+</span>}
                      <kbd className="rounded border border-slate-200 bg-slate-100 px-1.5 py-0.5 font-mono text-[10px] font-medium text-slate-700 whitespace-nowrap">
                        {k}
                      </kbd>
                    </React.Fragment>
                  ))}
                </span>
              </li>
            ))}
          </ul>
        </section>
      ))}
    </div>
  </div>
);

interface KeyboardShortcutsModalProps {
  open: boolean;
  onClose: () => void;
}

export const KeyboardShortcutsModal: React.FC<KeyboardShortcutsModalProps> = ({
  open,
  onClose,
}) => {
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

  if (!open) return null;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 backdrop-blur-[2px] p-3 sm:p-4"
      onClick={onClose}
    >
      <div
        role="dialog"
        aria-modal="true"
        aria-labelledby="keyboard-shortcuts-title"
        className="flex max-h-[88vh] w-full max-w-3xl flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-2xl"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="flex items-center justify-between gap-3 border-b border-slate-200 bg-slate-50/70 px-4 py-3 shrink-0">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#0D6E52]">
              <Keyboard className="h-4 w-4" />
            </div>
            <div className="min-w-0">
              <h2 id="keyboard-shortcuts-title" className="text-sm font-semibold text-slate-900">
                Keyboard shortcuts
              </h2>
              <p className="text-[11px] text-slate-500">
                On macOS, use Cmd in place of Ctrl (except Ctrl + Space for columns)
              </p>
            </div>
          </div>

          <button
            type="button"
            onClick={onClose}
            className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-200 hover:text-slate-800 cursor-pointer"
            aria-label="Close keyboard shortcuts"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Shortcut Groups */}
        <div className="flex-1 overflow-y-auto p-4 sm:p-5 grid-scroll">
          <KeyboardShortcutsContent />
        </div>
      </div>
    </div>
  );
};
