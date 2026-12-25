import { ChevronRight } from 'lucide-react';
import React, { useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';

export type ContextMenuItem =
  | {
      type?: 'item';
      id: string;
      label: string;
      icon?: React.ReactNode;
      shortcut?: string;
      danger?: boolean;
      disabled?: boolean;
      onSelect: () => void;
    }
  | {
      type: 'submenu';
      id: string;
      label: string;
      icon?: React.ReactNode;
      disabled?: boolean;
      children: ContextMenuItem[];
    }
  | {
      type: 'separator';
      id: string;
    }
  | {
      type: 'header';
      id: string;
      label: string;
    };

export interface ContextMenuProps {
  x: number;
  y: number;
  items: ContextMenuItem[];
  onClose: () => void;
}

export const ContextMenu: React.FC<ContextMenuProps> = ({ x, y, items, onClose }) => {
  const menuRef = useRef<HTMLDivElement>(null);
  const submenuRef = useRef<HTMLDivElement>(null);
  const [pos, setPos] = useState<{ left: number; top: number }>({ left: x, top: y });
  const [activeIndex, setActiveIndex] = useState<number>(-1);
  const [openSubmenu, setOpenSubmenu] = useState<{
    id: string;
    anchorRect: DOMRect;
    items: ContextMenuItem[];
  } | null>(null);
  const [subPos, setSubPos] = useState<{ left: number; top: number }>({ left: x, top: y });

  const actionableIndices = useMemo(
    () =>
      items
        .map((item, idx) =>
          (!item.type || item.type === 'item' || item.type === 'submenu') && !item.disabled
            ? idx
            : -1,
        )
        .filter((idx) => idx !== -1),
    [items],
  );

  // Measure and clamp menu inside the viewport with a small margin
  useLayoutEffect(() => {
    const el = menuRef.current;
    if (!el) return;
    const rect = el.getBoundingClientRect();
    const margin = 8;
    const maxLeft = Math.max(margin, window.innerWidth - rect.width - margin);
    const maxTop = Math.max(margin, window.innerHeight - rect.height - margin);
    const nextLeft = Math.max(margin, Math.min(x, maxLeft));
    const nextTop = Math.max(margin, Math.min(y, maxTop));
    setPos({ left: nextLeft, top: nextTop });
    setActiveIndex(-1);
    setOpenSubmenu(null);
  }, [x, y, items]);

  // Measure and position submenu to the right (or flip left near right viewport edge)
  useLayoutEffect(() => {
    if (!openSubmenu) return;
    const el = submenuRef.current;
    const w = el ? el.getBoundingClientRect().width : 220;
    const h = el ? el.getBoundingClientRect().height : 180;
    const margin = 8;
    const fitsRight = openSubmenu.anchorRect.right + 4 + w <= window.innerWidth - margin;
    const left = fitsRight
      ? openSubmenu.anchorRect.right + 2
      : Math.max(margin, openSubmenu.anchorRect.left - w - 2);
    const top = Math.max(
      margin,
      Math.min(openSubmenu.anchorRect.top - 4, window.innerHeight - h - margin),
    );
    setSubPos({ left, top });
  }, [openSubmenu]);

  useEffect(() => {
    const handlePointerDown = (e: MouseEvent | TouchEvent) => {
      const target = e.target as Node | null;
      if (menuRef.current && target && menuRef.current.contains(target)) return;
      if (submenuRef.current && target && submenuRef.current.contains(target)) return;
      onClose();
    };

    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        onClose();
        return;
      }
      if (actionableIndices.length === 0) return;

      if (e.key === 'ArrowDown') {
        e.preventDefault();
        e.stopPropagation();
        setActiveIndex((prev) => {
          const curPos = actionableIndices.indexOf(prev);
          return actionableIndices[(curPos + 1) % actionableIndices.length];
        });
      } else if (e.key === 'ArrowUp') {
        e.preventDefault();
        e.stopPropagation();
        setActiveIndex((prev) => {
          const curPos = actionableIndices.indexOf(prev);
          return curPos <= 0
            ? actionableIndices[actionableIndices.length - 1]
            : actionableIndices[curPos - 1];
        });
      } else if (e.key === 'Enter' && activeIndex >= 0) {
        const item = items[activeIndex];
        if (item && (!item.type || item.type === 'item') && !item.disabled) {
          e.preventDefault();
          e.stopPropagation();
          onClose();
          item.onSelect();
        }
      }
    };

    const handleScrollOrResize = () => {
      onClose();
    };

    window.addEventListener('mousedown', handlePointerDown, true);
    window.addEventListener('touchstart', handlePointerDown, true);
    window.addEventListener('keydown', handleKeyDown, true);
    window.addEventListener('resize', handleScrollOrResize);
    window.addEventListener('blur', handleScrollOrResize);
    window.addEventListener('scroll', handleScrollOrResize, true);
    return () => {
      window.removeEventListener('mousedown', handlePointerDown, true);
      window.removeEventListener('touchstart', handlePointerDown, true);
      window.removeEventListener('keydown', handleKeyDown, true);
      window.removeEventListener('resize', handleScrollOrResize);
      window.removeEventListener('blur', handleScrollOrResize);
      window.removeEventListener('scroll', handleScrollOrResize, true);
    };
  }, [onClose, actionableIndices, activeIndex, items]);

  if (typeof document === 'undefined' || items.length === 0) return null;

  const renderMenuItem = (
    item: ContextMenuItem,
    idx: number,
    isSubmenuItem: boolean,
  ) => {
    if (item.type === 'separator') {
      return <div key={item.id} role="separator" className="my-1 border-t border-slate-100" />;
    }
    if (item.type === 'header') {
      return (
        <div
          key={item.id}
          className="px-3 pt-1.5 pb-1 text-[10px] font-semibold uppercase tracking-wide text-slate-400 truncate"
        >
          {item.label}
        </div>
      );
    }
    if (item.type === 'submenu') {
      const isOpen = openSubmenu?.id === item.id;
      const isActive = !isSubmenuItem && (activeIndex === idx || isOpen);
      return (
        <button
          key={item.id}
          type="button"
          role="menuitem"
          aria-haspopup="menu"
          aria-expanded={isOpen}
          disabled={item.disabled}
          onMouseEnter={(e) => {
            if (item.disabled) return;
            setActiveIndex(idx);
            setOpenSubmenu({
              id: item.id,
              anchorRect: e.currentTarget.getBoundingClientRect(),
              items: item.children,
            });
          }}
          onClick={(e) => {
            if (item.disabled) return;
            const rect = e.currentTarget.getBoundingClientRect();
            setOpenSubmenu((prev) =>
              prev?.id === item.id
                ? null
                : { id: item.id, anchorRect: rect, items: item.children },
            );
          }}
          className={`flex w-full items-center gap-2.5 px-3 py-1.5 text-left transition-colors ${
            item.disabled
              ? 'cursor-not-allowed text-slate-300'
              : isActive
                ? 'bg-[#ECFDF5] text-[#065F46] cursor-pointer'
                : 'text-slate-700 hover:bg-slate-100 cursor-pointer'
          }`}
        >
          <span
            className={`flex h-3.5 w-3.5 shrink-0 items-center justify-center ${
              item.disabled
                ? 'text-slate-300'
                : isActive
                  ? 'text-[#0D6E52]'
                  : 'text-slate-500'
            }`}
          >
            {item.icon}
          </span>
          <span className="flex-1 truncate font-medium">{item.label}</span>
          <ChevronRight
            className={`h-3.5 w-3.5 shrink-0 ${
              item.disabled ? 'text-slate-300' : 'text-slate-400'
            }`}
          />
        </button>
      );
    }

    const isActive = !isSubmenuItem && activeIndex === idx;
    return (
      <button
        key={item.id}
        type="button"
        role="menuitem"
        disabled={item.disabled}
        onMouseEnter={() => {
          if (isSubmenuItem) return;
          if (!item.disabled) setActiveIndex(idx);
          setOpenSubmenu(null);
        }}
        onClick={() => {
          if (item.disabled) return;
          onClose();
          item.onSelect();
        }}
        className={`flex w-full items-center gap-2.5 px-3 py-1.5 text-left transition-colors ${
          item.disabled
            ? 'cursor-not-allowed text-slate-300'
            : item.danger
              ? isActive
                ? 'bg-red-50 text-red-700 cursor-pointer'
                : 'text-red-600 hover:bg-red-50 cursor-pointer'
              : isActive
                ? 'bg-[#ECFDF5] text-[#065F46] cursor-pointer'
                : 'text-slate-700 hover:bg-slate-100 cursor-pointer'
        }`}
      >
        <span
          className={`flex h-3.5 w-3.5 shrink-0 items-center justify-center ${
            item.disabled
              ? 'text-slate-300'
              : item.danger
                ? 'text-red-500'
                : isActive
                  ? 'text-[#0D6E52]'
                  : 'text-slate-500'
          }`}
        >
          {item.icon}
        </span>
        <span className="flex-1 truncate font-medium">{item.label}</span>
        {item.shortcut && (
          <span
            className={`ml-3 shrink-0 font-mono text-[10px] ${
              item.disabled ? 'text-slate-300' : 'text-slate-400'
            }`}
          >
            {item.shortcut}
          </span>
        )}
      </button>
    );
  };

  return createPortal(
    <>
      <div
        ref={menuRef}
        role="menu"
        aria-label="Context menu"
        style={{ left: `${pos.left}px`, top: `${pos.top}px` }}
        onContextMenu={(e) => {
          e.preventDefault();
          e.stopPropagation();
        }}
        onMouseDown={(e) => e.stopPropagation()}
        onClick={(e) => e.stopPropagation()}
        className="fixed z-[1200] min-w-[210px] max-w-[280px] rounded-lg border border-slate-200 bg-white py-1 text-xs text-slate-700 shadow-lg ring-1 ring-black/5 select-none"
      >
        {items.map((item, idx) => renderMenuItem(item, idx, false))}
      </div>
      {openSubmenu && (
        <div
          ref={submenuRef}
          role="menu"
          style={{ left: `${subPos.left}px`, top: `${subPos.top}px` }}
          onContextMenu={(e) => {
            e.preventDefault();
            e.stopPropagation();
          }}
          onMouseDown={(e) => e.stopPropagation()}
          onClick={(e) => e.stopPropagation()}
          className="fixed z-[1210] min-w-[205px] max-w-[260px] max-h-[320px] overflow-y-auto rounded-lg border border-slate-200 bg-white py-1 text-xs text-slate-700 shadow-lg ring-1 ring-black/5 select-none grid-scroll"
        >
          {openSubmenu.items.map((item, idx) => renderMenuItem(item, idx, true))}
        </div>
      )}
    </>,
    document.body,
  );
};
