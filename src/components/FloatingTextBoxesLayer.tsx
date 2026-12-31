import { ClipboardCopy, Copy, GripHorizontal, Pencil, Trash2 } from 'lucide-react';
import React, { useEffect, useRef, useState } from 'react';
import type {
  ChartLayout,
  DashboardTextBox,
  SheetData,
  SheetTextBox,
} from '../spreadsheet/types';
import { DashboardTextBoxCard } from './DashboardTextBoxCard';

const MIN_TEXTBOX_WIDTH = 220;
const MIN_TEXTBOX_HEIGHT = 110;
const MAX_TEXTBOX_WIDTH = 1400;
const MAX_TEXTBOX_HEIGHT = 1000;

export function clampTextBoxLayout(layout: ChartLayout): ChartLayout {
  return {
    x: Math.max(0, Math.round(layout.x)),
    y: Math.max(0, Math.round(layout.y)),
    width: Math.min(MAX_TEXTBOX_WIDTH, Math.max(MIN_TEXTBOX_WIDTH, Math.round(layout.width))),
    height: Math.min(MAX_TEXTBOX_HEIGHT, Math.max(MIN_TEXTBOX_HEIGHT, Math.round(layout.height))),
    ...(typeof layout.zIndex === 'number' ? { zIndex: layout.zIndex } : {}),
  };
}

interface FloatingTextBoxesLayerProps {
  sheet: SheetData;
  disabled?: boolean;
  /** Grid CSS zoom multiplier (e.g. 1 = 100%, 1.25 = 125%) so drags track the cursor 1:1 */
  zoom?: number;
  selectedTextBoxId: string | null;
  editingTextBoxId: string | null;
  onSelectTextBox: (id: string) => void;
  onStartEditTextBox: (id: string) => void;
  onStopEditTextBox: () => void;
  onUpdateTextBox: (id: string, next: DashboardTextBox) => void;
  onCopyTextBox: (id: string) => void;
  onDuplicateTextBox: (id: string) => void;
  onDeleteTextBox: (id: string) => void;
  onCommitTextBoxLayout: (id: string, layout: ChartLayout) => void;
  onTextBoxContextMenu?: (e: React.MouseEvent, id: string) => void;
}

interface ActiveDragState {
  id: string;
  mode: 'move' | 'resize';
  pointerId: number;
  startClientX: number;
  startClientY: number;
  initialLayout: ChartLayout;
  liveLayout: ChartLayout;
}

interface FloatingTextBoxCardProps {
  item: SheetTextBox;
  layout: ChartLayout;
  isSelected: boolean;
  isEditing: boolean;
  isDragging: boolean;
  isConfirmingDelete: boolean;
  onSelect: () => void;
  onStartEdit: () => void;
  onStopEdit: () => void;
  onChange: (next: DashboardTextBox) => void;
  onCopy: () => void;
  onDuplicate: () => void;
  onRequestDelete: () => void;
  onConfirmDelete: () => void;
  onCancelDelete: () => void;
  onPointerStart: (
    e: React.PointerEvent,
    mode: 'move' | 'resize',
    initialLayout: ChartLayout,
  ) => void;
  onContextMenu?: (e: React.MouseEvent) => void;
}

const FloatingTextBoxCard: React.FC<FloatingTextBoxCardProps> = React.memo(
  ({
    item,
    layout,
    isSelected,
    isEditing,
    isDragging,
    isConfirmingDelete,
    onSelect,
    onStartEdit,
    onStopEdit,
    onChange,
    onCopy,
    onDuplicate,
    onRequestDelete,
    onConfirmDelete,
    onCancelDelete,
    onPointerStart,
    onContextMenu,
  }) => {
    return (
      <div
        data-textbox-card={item.id}
        onMouseDown={(e) => {
          e.stopPropagation();
          onSelect();
        }}
        onTouchStart={(e) => {
          e.stopPropagation();
          onSelect();
        }}
        onClick={(e) => {
          e.stopPropagation();
        }}
        onDoubleClick={(e) => {
          e.stopPropagation();
        }}
        onKeyDown={(e) => {
          // Keep typing/shortcuts inside the rich text editor isolated from spreadsheet grid handlers
          if (isEditing) {
            e.stopPropagation();
          }
        }}
        onCopy={(e) => {
          if (isEditing) e.stopPropagation();
        }}
        onCut={(e) => {
          if (isEditing) e.stopPropagation();
        }}
        onPaste={(e) => {
          if (isEditing) e.stopPropagation();
        }}
        onContextMenu={(e) => {
          if (!onContextMenu) return;
          if (isEditing) return; // Allow native spellcheck/copy/paste menu while typing text
          e.preventDefault();
          e.stopPropagation();
          onSelect();
          onContextMenu(e);
        }}
        style={{
          left: `${layout.x}px`,
          top: `${layout.y}px`,
          width: `${layout.width}px`,
          height: `${layout.height}px`,
          zIndex: isEditing ? 1050 : isSelected ? 1010 : (layout.zIndex ?? 12),
        }}
        className={`group pointer-events-auto absolute top-0 left-0 flex flex-col overflow-hidden rounded-xl border bg-white transition-shadow duration-150 ${
          isSelected || isEditing
            ? 'border-[#0D6E52] ring-1 ring-[#0D6E52]/25 shadow-md'
            : 'border-slate-200 shadow-sm hover:border-slate-300 hover:shadow-md'
        } ${isDragging ? 'cursor-grabbing shadow-lg select-none' : ''}`}
      >
        {/* Slim draggable header bar */}
        <div
          onPointerDown={(e) => {
            if (e.button !== 0 && e.pointerType === 'mouse') return;
            if ((e.target as HTMLElement).closest('button')) return;
            onPointerStart(e, 'move', layout);
          }}
          onDoubleClick={(e) => {
            if ((e.target as HTMLElement).closest('button')) return;
            e.stopPropagation();
            onStartEdit();
          }}
          className={`flex h-7 shrink-0 items-center justify-between gap-2 border-b px-2 select-none touch-none ${
            isSelected || isEditing
              ? 'border-emerald-200/80 bg-[#ECFDF5]/70 cursor-grab active:cursor-grabbing'
              : 'border-slate-100 bg-slate-50/80 cursor-grab active:cursor-grabbing'
          }`}
        >
          <div className="flex min-w-0 items-center gap-1.5">
            <GripHorizontal
              className={`h-3.5 w-3.5 shrink-0 ${
                isSelected || isEditing ? 'text-[#0D6E52]/70' : 'text-slate-400'
              }`}
              aria-hidden="true"
            />
            <span className="truncate text-[11px] font-semibold text-slate-800">
              {item.textBox.title.trim() || 'Text Box'}
            </span>
          </div>

          <div
            className={`flex shrink-0 items-center gap-0.5 transition-opacity duration-150 ${
              isSelected || isEditing || isConfirmingDelete
                ? 'opacity-100'
                : 'opacity-100 sm:opacity-0 sm:group-hover:opacity-100 sm:group-focus-within:opacity-100'
            }`}
          >
            {isConfirmingDelete ? (
              <div className="flex items-center gap-1">
                <button
                  type="button"
                  onClick={(e) => {
                    e.stopPropagation();
                    onConfirmDelete();
                  }}
                  className="rounded bg-red-600 px-1.5 py-0.5 text-[10.5px] font-medium text-white hover:bg-red-700 whitespace-nowrap cursor-pointer"
                >
                  Delete
                </button>
                <button
                  type="button"
                  onClick={(e) => {
                    e.stopPropagation();
                    onCancelDelete();
                  }}
                  className="rounded px-1.5 py-0.5 text-[10.5px] font-medium text-slate-600 hover:bg-slate-200/80 whitespace-nowrap cursor-pointer"
                >
                  Cancel
                </button>
              </div>
            ) : (
              <>
                {!isEditing && (
                  <button
                    type="button"
                    onClick={(e) => {
                      e.stopPropagation();
                      onStartEdit();
                    }}
                    title="Edit text"
                    aria-label="Edit text"
                    className="inline-flex h-5 w-5 items-center justify-center rounded text-slate-500 hover:bg-slate-200/70 hover:text-[#0D6E52] cursor-pointer"
                  >
                    <Pencil className="h-3 w-3" />
                  </button>
                )}
                <button
                  type="button"
                  onClick={(e) => {
                    e.stopPropagation();
                    onCopy();
                  }}
                  title="Copy text box (paste on any sheet with Ctrl/⌘+V)"
                  aria-label="Copy text box"
                  className="inline-flex h-5 w-5 items-center justify-center rounded text-slate-500 hover:bg-slate-200/70 hover:text-[#0D6E52] cursor-pointer"
                >
                  <ClipboardCopy className="h-3 w-3" />
                </button>
                <button
                  type="button"
                  onClick={(e) => {
                    e.stopPropagation();
                    onDuplicate();
                  }}
                  title="Duplicate text box"
                  aria-label="Duplicate text box"
                  className="inline-flex h-5 w-5 items-center justify-center rounded text-slate-500 hover:bg-slate-200/70 hover:text-slate-900 cursor-pointer"
                >
                  <Copy className="h-3 w-3" />
                </button>
                <button
                  type="button"
                  onClick={(e) => {
                    e.stopPropagation();
                    onRequestDelete();
                  }}
                  title="Delete text box"
                  aria-label="Delete text box"
                  className="inline-flex h-5 w-5 items-center justify-center rounded text-slate-500 hover:bg-red-50 hover:text-red-600 cursor-pointer"
                >
                  <Trash2 className="h-3 w-3" />
                </button>
              </>
            )}
          </div>
        </div>

        {/* Rich Text Box Body */}
        <div className="relative flex-1 min-h-0 flex flex-col">
          <DashboardTextBoxCard
            textBox={item.textBox}
            isEditing={isEditing}
            onStartEdit={onStartEdit}
            onStopEdit={onStopEdit}
            onChange={onChange}
          />
        </div>

        {/* Bottom-right resize handle */}
        <div
          onPointerDown={(e) => {
            if (e.button !== 0 && e.pointerType === 'mouse') return;
            onPointerStart(e, 'resize', layout);
          }}
          title="Drag to resize text box"
          aria-label="Resize text box"
          role="separator"
          className={`absolute bottom-0 right-0 z-10 flex h-6 w-6 items-end justify-end p-1 cursor-nwse-resize touch-none transition-opacity duration-150 ${
            isSelected || isEditing
              ? 'opacity-100'
              : 'opacity-70 sm:opacity-0 sm:group-hover:opacity-100'
          }`}
        >
          <span
            className={`h-2.5 w-2.5 border-r-2 border-b-2 rounded-br-[2px] ${
              isSelected || isEditing ? 'border-[#0D6E52]' : 'border-slate-400'
            }`}
          />
        </div>
      </div>
    );
  },
);
FloatingTextBoxCard.displayName = 'FloatingTextBoxCard';

export const FloatingTextBoxesLayer: React.FC<FloatingTextBoxesLayerProps> = ({
  sheet,
  disabled = false,
  selectedTextBoxId,
  editingTextBoxId,
  onSelectTextBox,
  onStartEditTextBox,
  onStopEditTextBox,
  onUpdateTextBox,
  onCopyTextBox,
  onDuplicateTextBox,
  onDeleteTextBox,
  onCommitTextBoxLayout,
  onTextBoxContextMenu,
  zoom = 1,
}) => {
  const textBoxes = sheet.textBoxes ?? [];
  const [drag, setDrag] = useState<ActiveDragState | null>(null);
  const [confirmDeleteId, setConfirmDeleteId] = useState<string | null>(null);
  const dragRef = useRef<ActiveDragState | null>(null);
  dragRef.current = drag;
  const zoomRef = useRef(zoom);
  zoomRef.current = zoom > 0 ? zoom : 1;
  const commitRef = useRef(onCommitTextBoxLayout);
  commitRef.current = onCommitTextBoxLayout;

  const isDraggingAny = drag !== null;

  useEffect(() => {
    if (!isDraggingAny) return;
    const onMove = (e: PointerEvent) => {
      const active = dragRef.current;
      if (!active || e.pointerId !== active.pointerId) return;
      e.preventDefault();
      const scale = zoomRef.current;
      const dx = (e.clientX - active.startClientX) / scale;
      const dy = (e.clientY - active.startClientY) / scale;
      const next =
        active.mode === 'move'
          ? clampTextBoxLayout({
              ...active.initialLayout,
              x: active.initialLayout.x + dx,
              y: active.initialLayout.y + dy,
            })
          : clampTextBoxLayout({
              ...active.initialLayout,
              width: active.initialLayout.width + dx,
              height: active.initialLayout.height + dy,
            });
      setDrag((prev) => (prev ? { ...prev, liveLayout: next } : null));
    };

    const onEnd = (e: PointerEvent) => {
      const active = dragRef.current;
      if (!active || e.pointerId !== active.pointerId) return;
      const { id, initialLayout, liveLayout } = active;
      setDrag(null);
      const changed =
        liveLayout.x !== initialLayout.x ||
        liveLayout.y !== initialLayout.y ||
        liveLayout.width !== initialLayout.width ||
        liveLayout.height !== initialLayout.height;
      if (changed) {
        commitRef.current(id, liveLayout);
      }
    };

    window.addEventListener('pointermove', onMove, { passive: false });
    window.addEventListener('pointerup', onEnd);
    window.addEventListener('pointercancel', onEnd);
    return () => {
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onEnd);
      window.removeEventListener('pointercancel', onEnd);
    };
  }, [isDraggingAny]);

  if (textBoxes.length === 0) return null;

  return (
    <div
      className={`pointer-events-none absolute top-0 left-0 z-[20] transition-opacity duration-150 ${
        disabled ? 'opacity-45 [&_[data-textbox-card]]:!pointer-events-none' : ''
      }`}
    >
      {textBoxes.map((item) => {
        const activeLayout = drag?.id === item.id ? drag.liveLayout : item.layout;
        return (
          <FloatingTextBoxCard
            key={item.id}
            item={item}
            layout={activeLayout}
            isSelected={!disabled && selectedTextBoxId === item.id}
            isEditing={!disabled && editingTextBoxId === item.id}
            isDragging={drag?.id === item.id}
            isConfirmingDelete={!disabled && confirmDeleteId === item.id}
            onSelect={() => {
              if (disabled) return;
              if (selectedTextBoxId !== item.id) {
                setConfirmDeleteId(null);
                onSelectTextBox(item.id);
              }
            }}
            onStartEdit={() => {
              if (disabled) return;
              setConfirmDeleteId(null);
              onSelectTextBox(item.id);
              onStartEditTextBox(item.id);
            }}
            onStopEdit={onStopEditTextBox}
            onChange={(next) => onUpdateTextBox(item.id, next)}
            onCopy={() => {
              if (!disabled) onCopyTextBox(item.id);
            }}
            onDuplicate={() => {
              if (!disabled) {
                setConfirmDeleteId(null);
                onDuplicateTextBox(item.id);
              }
            }}
            onRequestDelete={() => {
              if (!disabled) setConfirmDeleteId(item.id);
            }}
            onConfirmDelete={() => {
              setConfirmDeleteId(null);
              onDeleteTextBox(item.id);
            }}
            onCancelDelete={() => setConfirmDeleteId(null)}
            onPointerStart={(e, mode, initialLayout) => {
              if (disabled) return;
              e.stopPropagation();
              e.preventDefault();
              onSelectTextBox(item.id);
              setConfirmDeleteId(null);
              setDrag({
                id: item.id,
                mode,
                pointerId: e.pointerId,
                startClientX: e.clientX,
                startClientY: e.clientY,
                initialLayout,
                liveLayout: initialLayout,
              });
            }}
            onContextMenu={
              !disabled && onTextBoxContextMenu
                ? (e) => onTextBoxContextMenu(e, item.id)
                : undefined
            }
          />
        );
      })}
    </div>
  );
};
