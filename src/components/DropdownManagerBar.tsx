import {
  ArrowLeft,
  Check,
  ChevronDownSquare,
  ChevronRight,
  ListPlus,
  Plus,
  Trash2,
  X,
} from 'lucide-react';
import React, { useEffect, useLayoutEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  DROPDOWN_COLOR_PRESETS,
  getDropdownColorPreset,
  pickNextDropdownColor,
} from '../spreadsheet/dropdownUtils';
import type { CellDropdown, DropdownOption } from '../spreadsheet/types';

interface DropdownManagerBarProps {
  dropdowns: CellDropdown[];
  activeDropdownId: string | null;
  anchorRect: DOMRect | null;
  selectedCellCount: number;
  selectionHasDropdown: boolean;
  usageCounts: Record<string, number>;
  onSelectDropdown: (id: string | null) => void;
  onCreateDropdown: (applyToSelection: boolean) => void;
  onRenameDropdown: (id: string, name: string) => void;
  onAddOption: (dropdownId: string, label: string, color: string) => void;
  onUpdateOption: (
    dropdownId: string,
    optionId: string,
    patch: { label?: string; color?: string },
  ) => void;
  onDeleteOption: (dropdownId: string, optionId: string) => void;
  onDeleteDropdown: (dropdownId: string) => void;
  onApplyToSelection: (dropdownId: string) => void;
  onRemoveFromSelection: () => void;
  onOpenFromRange?: (mode: 'create' | 'add', targetDropdownId?: string | null) => void;
  onClose: () => void;
}

export const DropdownManagerBar: React.FC<DropdownManagerBarProps> = ({
  dropdowns,
  activeDropdownId,
  anchorRect,
  selectedCellCount,
  selectionHasDropdown,
  usageCounts,
  onSelectDropdown,
  onCreateDropdown,
  onRenameDropdown,
  onAddOption,
  onUpdateOption,
  onDeleteOption,
  onDeleteDropdown,
  onApplyToSelection,
  onRemoveFromSelection,
  onOpenFromRange,
  onClose,
}) => {
  const active = activeDropdownId
    ? dropdowns.find((d) => d.id === activeDropdownId) ?? null
    : null;

  const panelRef = useRef<HTMLDivElement>(null);
  const colorPopoverRef = useRef<HTMLDivElement>(null);
  const addInputRef = useRef<HTMLInputElement>(null);

  const [pos, setPos] = useState<{ left: number; top: number }>({
    left: 16,
    top: 108,
  });
  const [newOptionLabel, setNewOptionLabel] = useState('');
  const [newOptionColor, setNewOptionColor] = useState<string>(() =>
    pickNextDropdownColor(active?.options.length ?? 0),
  );
  const [colorPickerTarget, setColorPickerTarget] = useState<
    | { kind: 'option'; optionId: string; rect: DOMRect }
    | { kind: 'new'; rect: DOMRect }
    | null
  >(null);
  const [confirmDelete, setConfirmDelete] = useState(false);
  const [optionDrafts, setOptionDrafts] = useState<Record<string, string>>({});
  const [nameDraft, setNameDraft] = useState(active?.name ?? '');

  useEffect(() => {
    setNameDraft(active?.name ?? '');
    setConfirmDelete(false);
    setColorPickerTarget(null);
    setNewOptionLabel('');
    setNewOptionColor(pickNextDropdownColor(active?.options.length ?? 0));
    setOptionDrafts({});
  }, [active?.id]);

  // Keep nameDraft synced if renamed externally (e.g., undo/redo)
  useEffect(() => {
    if (active) setNameDraft(active.name);
  }, [active?.name]);

  // Keep next color cycling nicely as options are added
  useEffect(() => {
    if (active) {
      setNewOptionColor(pickNextDropdownColor(active.options.length));
    }
  }, [active?.options.length]);

  // Position and clamp the popover below the toolbar button (or right side below toolbar)
  useLayoutEffect(() => {
    const el = panelRef.current;
    const width = active ? 320 : 288;
    const estHeight = el ? el.getBoundingClientRect().height : active ? 340 : 240;
    const margin = 8;
    const rawLeft = anchorRect
      ? anchorRect.left
      : window.innerWidth - width - 16;
    const rawTop = anchorRect ? anchorRect.bottom + 6 : 112;
    const left = Math.max(margin, Math.min(rawLeft, window.innerWidth - width - margin));
    const top = Math.max(margin, Math.min(rawTop, window.innerHeight - estHeight - margin));
    setPos({ left, top });
  }, [anchorRect, active, dropdowns.length, active?.options.length]);

  // Close popover on outside click or Escape (leaving color picker to consume its own Escape first)
  useEffect(() => {
    const onPointerDown = (e: MouseEvent | TouchEvent) => {
      const target = e.target as HTMLElement | null;
      if (!target) return;
      if (colorPopoverRef.current?.contains(target)) return;
      if (panelRef.current?.contains(target)) return;
      if (target.closest('[data-dropdown-manager-btn="true"]')) return;
      onClose();
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        if (colorPickerTarget) {
          setColorPickerTarget(null);
          return;
        }
        if (active) {
          onSelectDropdown(null);
          return;
        }
        onClose();
      }
    };
    const onResize = () => onClose();

    window.addEventListener('mousedown', onPointerDown, true);
    window.addEventListener('touchstart', onPointerDown, true);
    window.addEventListener('keydown', onKeyDown, true);
    window.addEventListener('resize', onResize);
    return () => {
      window.removeEventListener('mousedown', onPointerDown, true);
      window.removeEventListener('touchstart', onPointerDown, true);
      window.removeEventListener('keydown', onKeyDown, true);
      window.removeEventListener('resize', onResize);
    };
  }, [colorPickerTarget, active, onSelectDropdown, onClose]);

  const commitName = () => {
    if (!active) return;
    const trimmed = nameDraft.trim();
    if (!trimmed) {
      setNameDraft(active.name);
      return;
    }
    if (trimmed !== active.name) {
      onRenameDropdown(active.id, trimmed);
    }
  };

  const handleAddOptionSubmit = (e?: React.FormEvent) => {
    e?.preventDefault();
    if (!active) return;
    const trimmed = newOptionLabel.trim();
    if (!trimmed) {
      addInputRef.current?.focus();
      return;
    }
    const duplicate = active.options.some(
      (opt) => opt.label.trim().toLowerCase() === trimmed.toLowerCase(),
    );
    if (duplicate) {
      setNewOptionLabel('');
      return;
    }
    onAddOption(active.id, trimmed, newOptionColor);
    setNewOptionLabel('');
    addInputRef.current?.focus();
  };

  const commitOptionDraft = (opt: DropdownOption) => {
    if (!active) return;
    const draft = optionDrafts[opt.id];
    if (draft === undefined) return;
    const trimmed = draft.trim();
    setOptionDrafts((prev) => {
      const next = { ...prev };
      delete next[opt.id];
      return next;
    });
    if (!trimmed || trimmed === opt.label) return;
    const duplicate = active.options.some(
      (other) =>
        other.id !== opt.id &&
        other.label.trim().toLowerCase() === trimmed.toLowerCase(),
    );
    if (duplicate) return;
    onUpdateOption(active.id, opt.id, { label: trimmed });
  };

  const newColorPreset = getDropdownColorPreset(newOptionColor);
  const activeUsage = active ? usageCounts[active.id] ?? 0 : 0;

  return createPortal(
    <>
      <div
        ref={panelRef}
        role="dialog"
        aria-label={active ? `Edit ${active.name} dropdown` : 'Dropdowns'}
        style={{
          left: pos.left,
          top: pos.top,
          width: active ? 320 : 288,
        }}
        onMouseDown={(e) => e.stopPropagation()}
        onClick={(e) => e.stopPropagation()}
        className="fixed z-[1140] flex max-h-[min(460px,calc(100vh-120px))] flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-xl ring-1 ring-black/5 select-none"
      >
        {!active ? (
          /* STEP 1: Clean list of workbook dropdowns */
          <>
            <div className="flex items-center justify-between border-b border-slate-100 px-3 py-2.5 bg-slate-50/70 shrink-0">
              <div className="flex items-center gap-1.5">
                <ChevronDownSquare className="h-3.5 w-3.5 text-[#0D6E52]" />
                <span className="text-xs font-semibold text-slate-800">Dropdowns</span>
                {dropdowns.length > 0 && (
                  <span className="text-[11px] text-slate-400 tabular-nums">
                    ({dropdowns.length})
                  </span>
                )}
              </div>
              <button
                type="button"
                onClick={onClose}
                className="rounded-md p-1 text-slate-400 hover:bg-slate-200/70 hover:text-slate-700 cursor-pointer"
                aria-label="Close dropdowns menu"
              >
                <X className="h-3.5 w-3.5" />
              </button>
            </div>

            <div className="flex-1 overflow-y-auto py-1 grid-scroll">
              {dropdowns.length === 0 ? (
                <div className="px-4 py-6 text-center text-xs text-slate-400">
                  No dropdowns yet. Create one to add selectable choices to your cells.
                </div>
              ) : (
                dropdowns.map((dd) => {
                  const previewOpts = dd.options.slice(0, 3);
                  const count = usageCounts[dd.id] ?? 0;
                  return (
                    <button
                      key={dd.id}
                      type="button"
                      onClick={() => onSelectDropdown(dd.id)}
                      className="group flex w-full items-center gap-2.5 px-3 py-2 text-left transition-colors hover:bg-slate-50 cursor-pointer"
                    >
                      <div className="flex items-center -space-x-1 shrink-0" aria-hidden="true">
                        {previewOpts.length === 0 ? (
                          <span className="h-2.5 w-2.5 rounded-full bg-slate-300 ring-1 ring-white" />
                        ) : (
                          previewOpts.map((opt) => (
                            <span
                              key={opt.id}
                              className="h-2.5 w-2.5 rounded-full ring-1 ring-white"
                              style={{ backgroundColor: getDropdownColorPreset(opt.color).dot }}
                            />
                          ))
                        )}
                      </div>
                      <div className="min-w-0 flex-1">
                        <div className="truncate text-xs font-medium text-slate-800 group-hover:text-slate-950">
                          {dd.name}
                        </div>
                        <div className="text-[11px] text-slate-400 tabular-nums">
                          {dd.options.length}{' '}
                          {dd.options.length === 1 ? 'option' : 'options'}
                          {count > 0 ? ` · ${count} ${count === 1 ? 'cell' : 'cells'}` : ''}
                        </div>
                      </div>
                      <ChevronRight className="h-3.5 w-3.5 shrink-0 text-slate-300 group-hover:text-[#0D6E52] transition-colors" />
                    </button>
                  );
                })
              )}
            </div>

            <div className="flex flex-col gap-1 border-t border-slate-100 bg-slate-50/70 p-2 shrink-0">
              <button
                type="button"
                onClick={() => onCreateDropdown(true)}
                className="flex w-full items-center justify-center gap-1.5 rounded-lg bg-[#0D6E52] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[#0A5842] transition-colors cursor-pointer"
              >
                <Plus className="h-3.5 w-3.5" />
                <span>New dropdown</span>
              </button>
              {onOpenFromRange && (
                <button
                  type="button"
                  onClick={() => onOpenFromRange('create', null)}
                  className="flex w-full items-center justify-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:border-[#0D6E52]/40 hover:bg-[#ECFDF5] hover:text-[#065F46] transition-colors cursor-pointer"
                >
                  <ListPlus className="h-3.5 w-3.5" />
                  <span>
                    {selectedCellCount > 1
                      ? `From selection (${selectedCellCount} cells)`
                      : 'From selection'}
                  </span>
                </button>
              )}
              {selectionHasDropdown && (
                <button
                  type="button"
                  onClick={() => {
                    onRemoveFromSelection();
                    onClose();
                  }}
                  className="flex w-full items-center justify-center rounded-lg px-3 py-1 text-[11px] font-medium text-slate-500 hover:bg-red-50 hover:text-red-600 transition-colors cursor-pointer"
                >
                  Remove dropdown from selection
                </button>
              )}
            </div>
          </>
        ) : (
          /* STEP 2: Focused editor for the selected dropdown */
          <>
            <div className="flex items-center gap-1.5 border-b border-slate-100 px-2 py-2 bg-slate-50/70 shrink-0">
              <button
                type="button"
                onClick={() => onSelectDropdown(null)}
                className="inline-flex h-7 w-7 items-center justify-center rounded-md text-slate-500 hover:bg-slate-200/70 hover:text-slate-800 shrink-0 cursor-pointer"
                title="Back to dropdowns list"
                aria-label="Back to dropdowns list"
              >
                <ArrowLeft className="h-3.5 w-3.5" />
              </button>
              <input
                value={nameDraft}
                onChange={(e) => setNameDraft(e.target.value)}
                onBlur={commitName}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') {
                    e.preventDefault();
                    commitName();
                    e.currentTarget.blur();
                  } else if (e.key === 'Escape') {
                    e.preventDefault();
                    e.stopPropagation();
                    setNameDraft(active.name);
                    e.currentTarget.blur();
                  }
                }}
                placeholder="Dropdown name"
                aria-label="Dropdown name"
                className="h-7 min-w-0 flex-1 rounded-md border border-transparent bg-transparent px-1.5 text-base sm:text-xs font-semibold text-slate-900 hover:border-slate-200 hover:bg-white focus:border-[#0D6E52] focus:bg-white focus:outline-none focus:ring-1 focus:ring-[#0D6E52]/30"
              />
              {!confirmDelete && (
                <button
                  type="button"
                  onClick={() => setConfirmDelete(true)}
                  className="inline-flex h-7 w-7 items-center justify-center rounded-md text-slate-400 hover:bg-red-50 hover:text-red-600 shrink-0 cursor-pointer"
                  title={`Delete "${active.name}"`}
                  aria-label={`Delete ${active.name}`}
                >
                  <Trash2 className="h-3.5 w-3.5" />
                </button>
              )}
              <button
                type="button"
                onClick={onClose}
                className="inline-flex h-7 w-7 items-center justify-center rounded-md text-slate-400 hover:bg-slate-200/70 hover:text-slate-700 shrink-0 cursor-pointer"
                aria-label="Close dropdown editor"
              >
                <X className="h-3.5 w-3.5" />
              </button>
            </div>

            {confirmDelete && (
              <div className="flex items-center justify-between gap-2 border-b border-red-100 bg-red-50/90 px-3 py-2 text-xs text-red-700 shrink-0">
                <span className="truncate">Delete “{active.name}”?</span>
                <div className="flex items-center gap-1 shrink-0">
                  <button
                    type="button"
                    onClick={() => {
                      onDeleteDropdown(active.id);
                      setConfirmDelete(false);
                    }}
                    className="rounded-md bg-red-600 px-2 py-1 text-[11px] font-semibold text-white hover:bg-red-700 cursor-pointer"
                  >
                    Delete
                  </button>
                  <button
                    type="button"
                    onClick={() => setConfirmDelete(false)}
                    className="rounded-md border border-red-200 bg-white px-2 py-1 text-[11px] font-medium text-slate-600 hover:bg-slate-50 cursor-pointer"
                  >
                    Cancel
                  </button>
                </div>
              </div>
            )}

            <div className="flex-1 overflow-y-auto px-2.5 py-2 space-y-1.5 grid-scroll">
              {active.options.length === 0 ? (
                <div className="py-4 text-center text-xs text-slate-400">
                  No options yet. Add one below.
                </div>
              ) : (
                active.options.map((opt) => {
                  const preset = getDropdownColorPreset(opt.color);
                  const draft = optionDrafts[opt.id] ?? opt.label;
                  return (
                    <div
                      key={opt.id}
                      className="flex items-center gap-2 rounded-lg border border-slate-200/80 bg-white px-2 py-1 focus-within:border-[#0D6E52]/60"
                    >
                      <button
                        type="button"
                        onClick={(e) => {
                          const rect = e.currentTarget.getBoundingClientRect();
                          setColorPickerTarget((prev) =>
                            prev?.kind === 'option' && prev.optionId === opt.id
                              ? null
                              : { kind: 'option', optionId: opt.id, rect },
                          );
                        }}
                        className="flex h-5 w-5 shrink-0 items-center justify-center rounded-md border transition-transform hover:scale-105 cursor-pointer"
                        style={{
                          backgroundColor: preset.bg,
                          borderColor: preset.border,
                        }}
                        title={`Color: ${preset.label} — click to change`}
                        aria-label={`Change color for ${opt.label}`}
                      >
                        <span
                          className="h-2.5 w-2.5 rounded-full"
                          style={{ backgroundColor: preset.dot }}
                        />
                      </button>
                      <input
                        value={draft}
                        onChange={(e) =>
                          setOptionDrafts((prev) => ({ ...prev, [opt.id]: e.target.value }))
                        }
                        onBlur={() => commitOptionDraft(opt)}
                        onKeyDown={(e) => {
                          if (e.key === 'Enter') {
                            e.preventDefault();
                            commitOptionDraft(opt);
                            e.currentTarget.blur();
                          } else if (e.key === 'Escape') {
                            e.preventDefault();
                            e.stopPropagation();
                            setOptionDrafts((prev) => {
                              const next = { ...prev };
                              delete next[opt.id];
                              return next;
                            });
                            e.currentTarget.blur();
                          }
                        }}
                        aria-label={`Option label for ${opt.label}`}
                        className="min-w-0 flex-1 bg-transparent text-base sm:text-xs font-medium text-slate-800 focus:outline-none"
                      />
                      <button
                        type="button"
                        onClick={() => onDeleteOption(active.id, opt.id)}
                        className="inline-flex h-5 w-5 shrink-0 items-center justify-center rounded text-slate-300 hover:bg-slate-100 hover:text-slate-600 cursor-pointer"
                        title={`Remove "${opt.label}"`}
                        aria-label={`Remove option ${opt.label}`}
                      >
                        <X className="h-3 w-3" />
                      </button>
                    </div>
                  );
                })
              )}

              {/* Add option row */}
              <form
                onSubmit={handleAddOptionSubmit}
                className="flex items-center gap-2 rounded-lg border border-dashed border-slate-300 bg-slate-50/50 px-2 py-1 focus-within:border-[#0D6E52] focus-within:bg-white"
              >
                <button
                  type="button"
                  onClick={(e) => {
                    const rect = e.currentTarget.getBoundingClientRect();
                    setColorPickerTarget((prev) =>
                      prev?.kind === 'new' ? null : { kind: 'new', rect },
                    );
                  }}
                  className="flex h-5 w-5 shrink-0 items-center justify-center rounded-md border transition-transform hover:scale-105 cursor-pointer"
                  style={{
                    backgroundColor: newColorPreset.bg,
                    borderColor: newColorPreset.border,
                  }}
                  title={`New option color: ${newColorPreset.label}`}
                  aria-label="Pick color for new option"
                >
                  <span
                    className="h-2.5 w-2.5 rounded-full"
                    style={{ backgroundColor: newColorPreset.dot }}
                  />
                </button>
                <input
                  ref={addInputRef}
                  value={newOptionLabel}
                  onChange={(e) => setNewOptionLabel(e.target.value)}
                  placeholder="Add option…"
                  className="min-w-0 flex-1 bg-transparent text-base sm:text-xs text-slate-800 placeholder:text-slate-400 focus:outline-none"
                  aria-label="New dropdown option label"
                />
                <button
                  type="submit"
                  className="inline-flex h-5 w-5 shrink-0 items-center justify-center rounded bg-[#ECFDF5] text-[#0D6E52] hover:bg-[#D1FAE5] cursor-pointer"
                  title="Add option"
                  aria-label="Add option"
                >
                  <Plus className="h-3 w-3" />
                </button>
              </form>
              {onOpenFromRange && (
                <button
                  type="button"
                  onClick={() => onOpenFromRange('add', active.id)}
                  className="flex w-full items-center justify-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-[11px] font-medium text-slate-600 hover:border-[#0D6E52]/40 hover:bg-[#ECFDF5] hover:text-[#065F46] transition-colors cursor-pointer"
                >
                  <ListPlus className="h-3.5 w-3.5" />
                  <span>
                    {selectedCellCount > 1
                      ? `Add distinct from selection (${selectedCellCount})`
                      : 'Add from selection'}
                  </span>
                </button>
              )}
            </div>

            <div className="flex items-center justify-between gap-2 border-t border-slate-100 bg-slate-50/70 px-2.5 py-2 shrink-0">
              <span className="text-[11px] text-slate-400 tabular-nums">
                Used in {activeUsage} {activeUsage === 1 ? 'cell' : 'cells'}
              </span>
              <button
                type="button"
                onClick={() => onApplyToSelection(active.id)}
                className="inline-flex h-7 items-center gap-1.5 rounded-md bg-[#0D6E52] px-2.5 text-xs font-semibold text-white hover:bg-[#0A5842] transition-colors cursor-pointer whitespace-nowrap"
              >
                <Check className="h-3.5 w-3.5" />
                <span>
                  {selectedCellCount > 1
                    ? `Apply to ${selectedCellCount} cells`
                    : 'Apply to cell'}
                </span>
              </button>
            </div>
          </>
        )}
      </div>

      {/* Color swatch picker popover */}
      {colorPickerTarget && active && (() => {
        const left = Math.max(
          8,
          Math.min(colorPickerTarget.rect.left, window.innerWidth - 212),
        );
        const top = Math.min(colorPickerTarget.rect.bottom + 6, window.innerHeight - 108);
        const currentColor =
          colorPickerTarget.kind === 'new'
            ? newOptionColor
            : active.options.find((o) => o.id === colorPickerTarget.optionId)?.color ?? 'slate';
        return (
          <div
            ref={colorPopoverRef}
            style={{ top, left }}
            onMouseDown={(e) => e.stopPropagation()}
            onClick={(e) => e.stopPropagation()}
            className="fixed z-[1220] w-[204px] rounded-lg border border-slate-200 bg-white p-2 shadow-xl ring-1 ring-black/5"
          >
            <div className="mb-1.5 text-[10px] font-semibold uppercase tracking-wide text-slate-400">
              Option color
            </div>
            <div className="grid grid-cols-5 gap-1.5">
              {DROPDOWN_COLOR_PRESETS.map((preset) => {
                const isSelected = preset.id === currentColor;
                return (
                  <button
                    key={preset.id}
                    type="button"
                    title={preset.label}
                    aria-label={preset.label}
                    onClick={() => {
                      if (colorPickerTarget.kind === 'new') {
                        setNewOptionColor(preset.id);
                      } else {
                        onUpdateOption(active.id, colorPickerTarget.optionId, {
                          color: preset.id,
                        });
                      }
                      setColorPickerTarget(null);
                    }}
                    className={`flex h-7 w-7 items-center justify-center rounded-md border transition-transform hover:scale-105 cursor-pointer ${
                      isSelected ? 'ring-2 ring-[#0D6E52] ring-offset-1' : ''
                    }`}
                    style={{
                      backgroundColor: preset.bg,
                      borderColor: preset.border,
                    }}
                  >
                    <span
                      className="h-3 w-3 rounded-full"
                      style={{ backgroundColor: preset.dot }}
                    />
                  </button>
                );
              })}
            </div>
          </div>
        );
      })()}
    </>,
    document.body,
  );
};
