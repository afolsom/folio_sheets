import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  AlignVerticalJustifyCenter,
  AlignVerticalJustifyEnd,
  AlignVerticalJustifyStart,
  Bold,
  Check,
  Heading1,
  Heading2,
  Italic,
  List,
  ListOrdered,
  PaintBucket,
  Palette,
  RemoveFormatting,
  Strikethrough,
  Underline,
} from 'lucide-react';
import React, { useEffect, useRef, useState } from 'react';
import type {
  DashboardTextAlign,
  DashboardTextBlock,
  DashboardTextBox,
  DashboardTextFormat,
  DashboardTextRun,
  DashboardTextSize,
  DashboardTextVAlign,
} from '../spreadsheet/types';

interface DashboardTextBoxCardProps {
  textBox: DashboardTextBox;
  isEditing: boolean;
  readOnly?: boolean;
  onStartEdit: () => void;
  onStopEdit: () => void;
  onChange: (next: DashboardTextBox) => void;
}

const SAFE_COLOR_RE =
  /^(#[0-9a-fA-F]{3,8}|rgb\(\s*\d{1,3}\s*,\s*\d{1,3}\s*,\s*\d{1,3}\s*\)|rgba\(\s*\d{1,3}\s*,\s*\d{1,3}\s*,\s*\d{1,3}\s*,\s*(?:0|1|0?\.\d+)\s*\))$/;

const TEXT_SIZE_OPTIONS: Array<{ value: DashboardTextSize; label: string; className: string }> = [
  { value: 'sm', label: 'Small', className: 'text-xs leading-relaxed' },
  { value: 'base', label: 'Normal', className: 'text-sm leading-relaxed' },
  { value: 'lg', label: 'Large', className: 'text-base leading-relaxed' },
  { value: 'xl', label: 'XL', className: 'text-lg leading-snug' },
  { value: '2xl', label: '2XL', className: 'text-2xl leading-snug' },
];

const TEXT_COLOR_SWATCHES: Array<{ value: string; label: string; swatch: string }> = [
  { value: '', label: 'Default', swatch: '#0F172A' },
  { value: '#475569', label: 'Slate', swatch: '#475569' },
  { value: '#0D6E52', label: 'Emerald', swatch: '#0D6E52' },
  { value: '#1D4ED8', label: 'Blue', swatch: '#1D4ED8' },
  { value: '#B45309', label: 'Amber', swatch: '#B45309' },
  { value: '#BE123C', label: 'Rose', swatch: '#BE123C' },
  { value: '#6D28D9', label: 'Violet', swatch: '#6D28D9' },
  { value: '#0F766E', label: 'Teal', swatch: '#0F766E' },
];

const CARD_BG_PRESETS: Array<{ id: string; label: string; className: string; swatch: string }> = [
  { id: 'default', label: 'Default', className: 'bg-white', swatch: '#FFFFFF' },
  {
    id: 'slate',
    label: 'Soft Slate',
    className: 'bg-slate-50 dark:bg-slate-800/70',
    swatch: '#F1F5F9',
  },
  {
    id: 'emerald',
    label: 'Mint',
    className: 'bg-[#ECFDF5] dark:bg-emerald-950/45',
    swatch: '#D1FAE5',
  },
  {
    id: 'amber',
    label: 'Warm Amber',
    className: 'bg-amber-50 dark:bg-amber-950/40',
    swatch: '#FEF3C7',
  },
  {
    id: 'blue',
    label: 'Sky Blue',
    className: 'bg-sky-50 dark:bg-sky-950/40',
    swatch: '#E0F2FE',
  },
  {
    id: 'rose',
    label: 'Soft Rose',
    className: 'bg-rose-50 dark:bg-rose-950/40',
    swatch: '#FFE4E6',
  },
  {
    id: 'violet',
    label: 'Lavender',
    className: 'bg-violet-50 dark:bg-violet-950/40',
    swatch: '#EDE9FE',
  },
];

export function createDefaultDashboardTextBox(): DashboardTextBox {
  return {
    title: 'Notes',
    text: '',
    blocks: [],
    format: {
      fontSize: 'base',
      align: 'left',
      valign: 'top',
      bgColor: 'default',
    },
  };
}

function getBgClass(bgColor?: string): string {
  return CARD_BG_PRESETS.find((p) => p.id === bgColor)?.className ?? 'bg-white';
}

function getSizeClass(size?: DashboardTextSize): string {
  return TEXT_SIZE_OPTIONS.find((s) => s.value === size)?.className ?? 'text-sm leading-relaxed';
}

function getAlignClass(align?: DashboardTextAlign): string {
  if (align === 'center') return 'text-center';
  if (align === 'right') return 'text-right';
  return 'text-left';
}

function getVAlignClass(valign?: DashboardTextVAlign): string {
  if (valign === 'middle') return 'justify-center';
  if (valign === 'bottom') return 'justify-end';
  return 'justify-start';
}

function sanitizeColor(raw: string | undefined | null): string | undefined {
  if (!raw) return undefined;
  const trimmed = raw.trim();
  return SAFE_COLOR_RE.test(trimmed) ? trimmed : undefined;
}

/**
 * Extract safe structured inline runs from a DOM element inside contentEditable.
 */
function extractRunsFromNode(
  node: Node,
  inherited: Omit<DashboardTextRun, 'text'> = {},
): DashboardTextRun[] {
  if (node.nodeType === Node.TEXT_NODE) {
    const val = node.textContent ?? '';
    if (!val) return [];
    const cleaned: Omit<DashboardTextRun, 'text'> = {};
    if (inherited.bold) cleaned.bold = true;
    if (inherited.italic) cleaned.italic = true;
    if (inherited.underline) cleaned.underline = true;
    if (inherited.strike) cleaned.strike = true;
    if (inherited.color) cleaned.color = inherited.color;
    return [{ text: val, ...cleaned }];
  }
  if (node.nodeType !== Node.ELEMENT_NODE) return [];
  const el = node as HTMLElement;
  const tag = el.tagName.toLowerCase();
  if (tag === 'br') {
    const cleaned: Omit<DashboardTextRun, 'text'> = {};
    if (inherited.bold) cleaned.bold = true;
    if (inherited.italic) cleaned.italic = true;
    if (inherited.underline) cleaned.underline = true;
    if (inherited.strike) cleaned.strike = true;
    if (inherited.color) cleaned.color = inherited.color;
    return [{ text: '\n', ...cleaned }];
  }

  const next: Omit<DashboardTextRun, 'text'> = { ...inherited };
  if (tag === 'b' || tag === 'strong') next.bold = true;
  if (tag === 'i' || tag === 'em') next.italic = true;
  if (tag === 'u') next.underline = true;
  if (tag === 's' || tag === 'strike' || tag === 'del') next.strike = true;

  const style = el.style;
  if (style) {
    if (style.fontWeight) {
      const fw = style.fontWeight.trim().toLowerCase();
      if (fw === 'bold' || fw === 'bolder' || Number(fw) >= 600) next.bold = true;
      else if (fw === 'normal' || fw === 'lighter' || (Number(fw) > 0 && Number(fw) < 600)) {
        next.bold = false;
      }
    }
    if (style.fontStyle) {
      const fs = style.fontStyle.trim().toLowerCase();
      if (fs === 'italic' || fs === 'oblique') next.italic = true;
      else if (fs === 'normal') next.italic = false;
    }
    const dec = (style.textDecorationLine || style.textDecoration || '').trim().toLowerCase();
    if (dec) {
      if (dec === 'none') {
        next.underline = false;
        next.strike = false;
      } else {
        if (dec.includes('underline')) next.underline = true;
        if (dec.includes('line-through')) next.strike = true;
      }
    }
    const c = sanitizeColor(style.color);
    if (c) next.color = c;
  }
  if (tag === 'font') {
    const c = sanitizeColor(el.getAttribute('color'));
    if (c) next.color = c;
  }

  const out: DashboardTextRun[] = [];
  el.childNodes.forEach((child) => {
    out.push(...extractRunsFromNode(child, next));
  });
  return out;
}

function mergeAdjacentRuns(runs: DashboardTextRun[]): DashboardTextRun[] {
  const out: DashboardTextRun[] = [];
  for (const r of runs) {
    if (!r.text) continue;
    const prev = out[out.length - 1];
    if (
      prev &&
      Boolean(prev.bold) === Boolean(r.bold) &&
      Boolean(prev.italic) === Boolean(r.italic) &&
      Boolean(prev.underline) === Boolean(r.underline) &&
      Boolean(prev.strike) === Boolean(r.strike) &&
      prev.color === r.color
    ) {
      prev.text += r.text;
    } else {
      out.push({ ...r });
    }
  }
  return out;
}

function stripEmptySingleBreak(runs: DashboardTextRun[]): DashboardTextRun[] {
  if (runs.length === 1 && runs[0].text === '\n') return [];
  return runs;
}

function hasNestedBlockElement(el: HTMLElement): boolean {
  for (const child of Array.from(el.childNodes)) {
    if (child.nodeType !== Node.ELEMENT_NODE) continue;
    const tag = (child as HTMLElement).tagName.toLowerCase();
    if (
      tag === 'ul' ||
      tag === 'ol' ||
      tag === 'p' ||
      tag === 'div' ||
      tag === 'h1' ||
      tag === 'h2' ||
      tag === 'h3'
    ) {
      return true;
    }
  }
  return false;
}

/**
 * Safely serialize contentEditable DOM into structured DashboardTextBlock[] + plain text.
 * Recursively preserves nested lists/headings that browsers sometimes wrap inside <div>.
 */
function serializeEditorToBlocks(root: HTMLElement): {
  blocks: DashboardTextBlock[];
  text: string;
} {
  const blocks: DashboardTextBlock[] = [];

  const collectFromContainer = (
    container: HTMLElement,
    inherited: Omit<DashboardTextRun, 'text'> = {},
  ) => {
    let pendingInline: DashboardTextRun[] = [];

    const flushInline = () => {
      const merged = stripEmptySingleBreak(mergeAdjacentRuns(pendingInline));
      pendingInline = [];
      if (merged.length > 0) {
        blocks.push({ type: 'p', runs: merged });
      }
    };

    container.childNodes.forEach((child) => {
      if (child.nodeType === Node.TEXT_NODE) {
        if (child.textContent) {
          pendingInline.push({ text: child.textContent, ...inherited });
        }
        return;
      }
      if (child.nodeType !== Node.ELEMENT_NODE) return;
      const el = child as HTMLElement;
      const tag = el.tagName.toLowerCase();

      if (tag === 'ul' || tag === 'ol') {
        flushInline();
        const items: DashboardTextRun[][] = [];
        el.childNodes.forEach((listChild) => {
          if (listChild.nodeType !== Node.ELEMENT_NODE) return;
          const li = listChild as HTMLElement;
          const liTag = li.tagName.toLowerCase();
          if (liTag === 'li') {
            // Collect direct inline content of the <li> without swallowing nested lists
            const inlineRuns: DashboardTextRun[] = [];
            const nestedLists: HTMLElement[] = [];
            li.childNodes.forEach((c) => {
              if (c.nodeType === Node.ELEMENT_NODE) {
                const ct = (c as HTMLElement).tagName.toLowerCase();
                if (ct === 'ul' || ct === 'ol') {
                  nestedLists.push(c as HTMLElement);
                  return;
                }
              }
              inlineRuns.push(...extractRunsFromNode(c, inherited));
            });
            items.push(stripEmptySingleBreak(mergeAdjacentRuns(inlineRuns)));
            if (nestedLists.length > 0) {
              // Flush current list before appending nested list blocks cleanly
              if (items.length > 0) {
                blocks.push({ type: tag, runs: [], items: [...items] });
                items.length = 0;
              }
              for (const nl of nestedLists) {
                const holder = document.createElement('div');
                holder.appendChild(nl.cloneNode(true));
                collectFromContainer(holder, inherited);
              }
            }
          } else if (liTag === 'ul' || liTag === 'ol') {
            if (items.length > 0) {
              blocks.push({ type: tag, runs: [], items: [...items] });
              items.length = 0;
            }
            const holder = document.createElement('div');
            holder.appendChild(li.cloneNode(true));
            collectFromContainer(holder, inherited);
          }
        });
        if (items.length > 0) {
          blocks.push({ type: tag, runs: [], items });
        }
        return;
      }

      if (tag === 'h1' || tag === 'h2' || tag === 'h3' || tag === 'p' || tag === 'div') {
        flushInline();
        // If a <div> wraps block-level children (e.g. Chrome wraps lists/paragraphs in <div>), recurse!
        if (tag === 'div' && hasNestedBlockElement(el)) {
          collectFromContainer(el, inherited);
          return;
        }
        const blockType: DashboardTextBlock['type'] =
          tag === 'h1' ? 'h1' : tag === 'h2' || tag === 'h3' ? 'h2' : 'p';
        const runs = stripEmptySingleBreak(mergeAdjacentRuns(extractRunsFromNode(el, inherited)));
        blocks.push({ type: blockType, runs });
        return;
      }

      pendingInline.push(...extractRunsFromNode(el, inherited));
    });

    flushInline();
  };

  collectFromContainer(root);

  const textParts: string[] = [];
  for (const b of blocks) {
    if ((b.type === 'ul' || b.type === 'ol') && b.items) {
      for (const item of b.items) {
        textParts.push(item.map((r) => r.text).join(''));
      }
    } else {
      textParts.push(b.runs.map((r) => r.text).join(''));
    }
  }

  return {
    blocks,
    text: textParts.join('\n').replace(/\n+$/g, ''),
  };
}

/**
 * Populate contentEditable DOM safely using DOM APIs (never innerHTML).
 * Uses semantic <strong>/<em>/<u>/<s> tags so browser execCommand toggling stays accurate.
 */
function populateEditorFromTextBox(root: HTMLElement, textBox: DashboardTextBox) {
  while (root.firstChild) root.removeChild(root.firstChild);

  const appendRuns = (parent: HTMLElement, runs: DashboardTextRun[]) => {
    if (runs.length === 0) {
      parent.appendChild(document.createElement('br'));
      return;
    }
    for (const run of runs) {
      if (run.text === '\n') {
        parent.appendChild(document.createElement('br'));
        continue;
      }
      const parts = run.text.split('\n');
      parts.forEach((part, idx) => {
        if (idx > 0) parent.appendChild(document.createElement('br'));
        if (!part) return;
        let node: Node = document.createTextNode(part);
        const safeColor = sanitizeColor(run.color);
        if (safeColor) {
          const span = document.createElement('span');
          span.style.color = safeColor;
          span.appendChild(node);
          node = span;
        }
        if (run.strike) {
          const s = document.createElement('s');
          s.appendChild(node);
          node = s;
        }
        if (run.underline) {
          const u = document.createElement('u');
          u.appendChild(node);
          node = u;
        }
        if (run.italic) {
          const em = document.createElement('em');
          em.appendChild(node);
          node = em;
        }
        if (run.bold) {
          const strong = document.createElement('strong');
          strong.appendChild(node);
          node = strong;
        }
        parent.appendChild(node);
      });
    }
  };

  if (textBox.blocks && textBox.blocks.length > 0) {
    for (const block of textBox.blocks) {
      if (block.type === 'ul' || block.type === 'ol') {
        const listEl = document.createElement(block.type);
        const items = block.items && block.items.length > 0 ? block.items : [block.runs];
        for (const itemRuns of items) {
          const li = document.createElement('li');
          appendRuns(li, itemRuns);
          listEl.appendChild(li);
        }
        root.appendChild(listEl);
      } else {
        const tag = block.type === 'h1' ? 'h1' : block.type === 'h2' ? 'h2' : 'p';
        const el = document.createElement(tag);
        appendRuns(el, block.runs);
        root.appendChild(el);
      }
    }
    return;
  }

  if (textBox.text) {
    const lines = textBox.text.split('\n');
    for (const line of lines) {
      const p = document.createElement('p');
      if (line) p.textContent = line;
      else p.appendChild(document.createElement('br'));
      root.appendChild(p);
    }
  }
}

function renderRunsReact(runs: DashboardTextRun[], keyPrefix: string): React.ReactNode {
  if (runs.length === 0) return <br />;
  return runs.map((run, idx) => {
    const safeColor = sanitizeColor(run.color);
    const decorations: string[] = [];
    if (run.underline) decorations.push('underline');
    if (run.strike) decorations.push('line-through');
    const style: React.CSSProperties | undefined =
      run.bold || run.italic || decorations.length > 0 || safeColor
        ? {
            ...(run.bold ? { fontWeight: 700 } : {}),
            ...(run.italic ? { fontStyle: 'italic' } : {}),
            ...(decorations.length > 0 ? { textDecorationLine: decorations.join(' ') } : {}),
            ...(safeColor ? { color: safeColor } : {}),
          }
        : undefined;

    if (!style) {
      return <React.Fragment key={`${keyPrefix}-${idx}`}>{run.text}</React.Fragment>;
    }
    return (
      <span key={`${keyPrefix}-${idx}`} style={style}>
        {run.text}
      </span>
    );
  });
}

function getListAlignClass(align?: DashboardTextAlign): string {
  if (align === 'center') return 'w-fit mx-auto text-left max-w-full';
  if (align === 'right') return 'w-fit ml-auto text-left max-w-full';
  return 'text-left max-w-full';
}

function getEditorListAlignClass(align?: DashboardTextAlign): string {
  if (align === 'center') {
    return '[&_ul]:w-fit [&_ul]:mx-auto [&_ul]:text-left [&_ol]:w-fit [&_ol]:mx-auto [&_ol]:text-left';
  }
  if (align === 'right') {
    return '[&_ul]:w-fit [&_ul]:ml-auto [&_ul]:text-left [&_ol]:w-fit [&_ol]:ml-auto [&_ol]:text-left';
  }
  return '[&_ul]:text-left [&_ol]:text-left';
}

function renderBlocksReact(textBox: DashboardTextBox): React.ReactNode {
  const blocks = textBox.blocks;
  const listAlignClass = getListAlignClass(textBox.format?.align);
  if (blocks && blocks.length > 0) {
    return blocks.map((block, bIdx) => {
      if (block.type === 'h1') {
        return (
          <h3 key={bIdx} className="text-[1.45em] font-bold leading-snug tracking-tight mb-1">
            {renderRunsReact(block.runs, `b${bIdx}`)}
          </h3>
        );
      }
      if (block.type === 'h2') {
        return (
          <h4 key={bIdx} className="text-[1.2em] font-semibold leading-snug mb-1">
            {renderRunsReact(block.runs, `b${bIdx}`)}
          </h4>
        );
      }
      if (block.type === 'ul') {
        const items = block.items && block.items.length > 0 ? block.items : [block.runs];
        return (
          <ul key={bIdx} className={`list-disc pl-5 space-y-0.5 my-1 ${listAlignClass}`}>
            {items.map((itemRuns, iIdx) => (
              <li key={iIdx}>{renderRunsReact(itemRuns, `b${bIdx}-i${iIdx}`)}</li>
            ))}
          </ul>
        );
      }
      if (block.type === 'ol') {
        const items = block.items && block.items.length > 0 ? block.items : [block.runs];
        return (
          <ol key={bIdx} className={`list-decimal pl-5 space-y-0.5 my-1 ${listAlignClass}`}>
            {items.map((itemRuns, iIdx) => (
              <li key={iIdx}>{renderRunsReact(itemRuns, `b${bIdx}-i${iIdx}`)}</li>
            ))}
          </ol>
        );
      }
      return (
        <p key={bIdx} className="min-h-[1.3em] whitespace-pre-wrap break-words">
          {renderRunsReact(block.runs, `b${bIdx}`)}
        </p>
      );
    });
  }

  return textBox.text.split('\n').map((line, idx) => (
    <p key={idx} className="min-h-[1.3em] whitespace-pre-wrap break-words">
      {line || <br />}
    </p>
  ));
}

export const DashboardTextBoxCard = React.memo<DashboardTextBoxCardProps>(
  ({ textBox, isEditing, readOnly = false, onStartEdit, onStopEdit, onChange }) => {
    const editorRef = useRef<HTMLDivElement>(null);
    const [openPopover, setOpenPopover] = useState<'textColor' | 'bgColor' | null>(null);
    const popoverContainerRef = useRef<HTMLDivElement>(null);
    const [activeCmds, setActiveCmds] = useState({
      bold: false,
      italic: false,
      underline: false,
      strike: false,
      ul: false,
      ol: false,
      block: 'p' as 'p' | 'h1' | 'h2',
    });

    // Keep latest textBox ref for edit-mode initialization and synchronous back-to-back updates
    const textBoxRef = useRef(textBox);
    textBoxRef.current = textBox;

    const refreshActiveCmds = () => {
      const el = editorRef.current;
      if (!el || !isEditing) return;
      const sel = window.getSelection();
      if (!sel || sel.rangeCount === 0 || !el.contains(sel.anchorNode)) return;
      try {
        const rawBlock = String(document.queryCommandValue('formatBlock') || '')
          .toLowerCase()
          .replace(/[<>]/g, '');
        const block: 'p' | 'h1' | 'h2' =
          rawBlock === 'h1' ? 'h1' : rawBlock === 'h2' || rawBlock === 'h3' ? 'h2' : 'p';
        setActiveCmds({
          bold: Boolean(document.queryCommandState('bold')),
          italic: Boolean(document.queryCommandState('italic')),
          underline: Boolean(document.queryCommandState('underline')),
          strike: Boolean(document.queryCommandState('strikeThrough')),
          ul: Boolean(document.queryCommandState('insertUnorderedList')),
          ol: Boolean(document.queryCommandState('insertOrderedList')),
          block,
        });
      } catch {
        // Ignore queryCommand errors in restricted browsers
      }
    };

    // Populate contentEditable safely when entering edit mode
    useEffect(() => {
      if (!isEditing) {
        setOpenPopover(null);
        return;
      }
      const el = editorRef.current;
      if (!el) return;
      populateEditorFromTextBox(el, textBoxRef.current);
      requestAnimationFrame(() => {
        if (!editorRef.current) return;
        el.focus();
        // Place caret at the end of existing text
        const sel = window.getSelection();
        if (sel) {
          const range = document.createRange();
          range.selectNodeContents(el);
          range.collapse(false);
          sel.removeAllRanges();
          sel.addRange(range);
        }
        refreshActiveCmds();
      });
    }, [isEditing]);

    useEffect(() => {
      if (!isEditing) return;
      const onSelChange = () => refreshActiveCmds();
      document.addEventListener('selectionchange', onSelChange);
      return () => document.removeEventListener('selectionchange', onSelChange);
    }, [isEditing]);

    useEffect(() => {
      if (!openPopover) return;
      const onDocDown = (e: MouseEvent) => {
        if (
          popoverContainerRef.current &&
          !popoverContainerRef.current.contains(e.target as Node)
        ) {
          setOpenPopover(null);
        }
      };
      document.addEventListener('mousedown', onDocDown);
      return () => document.removeEventListener('mousedown', onDocDown);
    }, [openPopover]);

    const format = textBox.format ?? {};
    const bgClass = getBgClass(format.bgColor);
    const sizeClass = getSizeClass(format.fontSize);
    const alignClass = getAlignClass(format.align);
    const valignClass = getVAlignClass(format.valign);

    const hasContent =
      textBox.text.trim().length > 0 ||
      Boolean(
        textBox.blocks?.some(
          (b) =>
            b.runs.some((r) => r.text.trim().length > 0) ||
            b.items?.some((it) => it.some((r) => r.text.trim().length > 0)),
        ),
      );

    const emitChange = (next: DashboardTextBox) => {
      textBoxRef.current = next;
      onChange(next);
    };

    const commitEditorDom = () => {
      const el = editorRef.current;
      if (!el) return;
      const { blocks, text } = serializeEditorToBlocks(el);
      emitChange({ ...textBoxRef.current, blocks, text });
    };

    const runExecCommand = (command: string, value?: string) => {
      const el = editorRef.current;
      if (!el) return;
      el.focus();
      try {
        document.execCommand(command, false, value);
      } catch {
        // Ignore unsupported browser commands gracefully
      }
      commitEditorDom();
      refreshActiveCmds();
    };

    const updateFormat = (patch: Partial<DashboardTextFormat>) => {
      emitChange({
        ...textBoxRef.current,
        format: { ...textBoxRef.current.format, ...patch },
      });
    };

    const applyBlockTag = (tag: 'P' | 'H1' | 'H2') => {
      runExecCommand('formatBlock', `<${tag}>`);
    };

    const clearSelectionTextColor = (root: HTMLElement, sel: Selection) => {
      const range = sel.getRangeAt(0);
      const fragment = range.extractContents();
      const stripColor = (node: Node) => {
        if (node.nodeType === Node.ELEMENT_NODE) {
          const elem = node as HTMLElement;
          if (elem.style?.color) {
            elem.style.removeProperty('color');
          }
          if (elem.tagName.toLowerCase() === 'font' && elem.hasAttribute('color')) {
            elem.removeAttribute('color');
          }
        }
        node.childNodes.forEach(stripColor);
      };
      stripColor(fragment);
      range.insertNode(fragment);
      // Clean any ancestor color wrapper that held only the selected text
      let cur: Node | null = range.commonAncestorContainer;
      while (cur && cur !== root) {
        if (cur.nodeType === Node.ELEMENT_NODE) {
          const elem = cur as HTMLElement;
          if (!elem.textContent?.trim()) {
            if (elem.style?.color) elem.style.removeProperty('color');
            if (elem.tagName.toLowerCase() === 'font' && elem.hasAttribute('color')) {
              elem.removeAttribute('color');
            }
          }
        }
        cur = cur.parentNode;
      }
      root.normalize();
      commitEditorDom();
      refreshActiveCmds();
    };

    const applyTextColor = (hex: string) => {
      const el = editorRef.current;
      const sel = window.getSelection();
      const hasSelectionInEditor =
        el &&
        sel &&
        !sel.isCollapsed &&
        sel.rangeCount > 0 &&
        el.contains(sel.getRangeAt(0).commonAncestorContainer);

      if (hasSelectionInEditor && el && sel) {
        if (!hex) {
          clearSelectionTextColor(el, sel);
        } else {
          runExecCommand('foreColor', hex);
        }
      } else {
        updateFormat({ textColor: hex || undefined });
      }
      setOpenPopover(null);
    };

    const handleClearFormatting = () => {
      const el = editorRef.current;
      if (el) {
        el.focus();
        try {
          document.execCommand('removeFormat', false);
        } catch {
          // Ignore unsupported browser commands gracefully
        }
      }
      const nextContent = el ? serializeEditorToBlocks(el) : { blocks: textBoxRef.current.blocks, text: textBoxRef.current.text };
      emitChange({
        ...textBoxRef.current,
        blocks: nextContent.blocks,
        text: nextContent.text,
        format: {
          ...textBoxRef.current.format,
          bold: false,
          italic: false,
          underline: false,
          strike: false,
          textColor: undefined,
          fontSize: 'base',
          align: 'left',
        },
      });
      refreshActiveCmds();
    };

    const bodyStyle: React.CSSProperties = {
      ...(format.textColor && sanitizeColor(format.textColor)
        ? { color: sanitizeColor(format.textColor) }
        : {}),
    };

    const toolbarBtnClass = (active: boolean) =>
      `inline-flex h-6 w-6 items-center justify-center rounded cursor-pointer ${
        active
          ? 'bg-[#ECFDF5] text-[#065F46]'
          : 'text-slate-600 hover:bg-slate-200/80 hover:text-slate-900'
      }`;

    return (
      <div
        className={`flex h-full min-h-0 flex-col rounded-b-xl transition-colors ${bgClass}`}
      >
        {isEditing && (
          <div
            ref={popoverContainerRef}
            onMouseDown={(e) => {
              // Keep focus & selection inside contentEditable when clicking toolbar buttons
              if ((e.target as HTMLElement).tagName !== 'INPUT' && (e.target as HTMLElement).tagName !== 'SELECT') {
                e.preventDefault();
              }
            }}
            className="flex flex-wrap items-center gap-1 border-b border-slate-200 bg-slate-50/90 px-2 py-1.5 shrink-0"
          >
            {/* Title input */}
            <input
              type="text"
              value={textBox.title}
              onChange={(e) => emitChange({ ...textBoxRef.current, title: e.target.value })}
              placeholder="Title…"
              aria-label="Text box title"
              className="h-6 w-24 sm:w-28 rounded border border-slate-200 bg-white px-1.5 text-[11px] font-medium text-slate-800 focus:border-[#0D6E52] focus:outline-none"
            />

            <span className="h-4 w-px bg-slate-200 mx-0.5" aria-hidden="true" />

            {/* Block Style */}
            <button
              type="button"
              onClick={() => applyBlockTag('P')}
              title="Normal paragraph"
              className={`inline-flex h-6 px-1.5 items-center justify-center rounded text-[11px] font-semibold cursor-pointer ${
                activeCmds.block === 'p' && !activeCmds.ul && !activeCmds.ol
                  ? 'bg-[#ECFDF5] text-[#065F46]'
                  : 'text-slate-600 hover:bg-slate-200/80 hover:text-slate-900'
              }`}
            >
              P
            </button>
            <button
              type="button"
              onClick={() => applyBlockTag('H1')}
              title="Heading 1"
              className={toolbarBtnClass(activeCmds.block === 'h1')}
            >
              <Heading1 className="h-3.5 w-3.5" />
            </button>
            <button
              type="button"
              onClick={() => applyBlockTag('H2')}
              title="Heading 2"
              className={toolbarBtnClass(activeCmds.block === 'h2')}
            >
              <Heading2 className="h-3.5 w-3.5" />
            </button>

            {/* Font Size */}
            <select
              value={format.fontSize ?? 'base'}
              onChange={(e) =>
                updateFormat({ fontSize: e.target.value as DashboardTextSize })
              }
              aria-label="Text size"
              className="h-6 rounded border border-slate-200 bg-white px-1 text-[11px] text-slate-700 focus:border-[#0D6E52] focus:outline-none cursor-pointer"
            >
              {TEXT_SIZE_OPTIONS.map((opt) => (
                <option key={opt.value} value={opt.value}>
                  {opt.label}
                </option>
              ))}
            </select>

            <span className="h-4 w-px bg-slate-200 mx-0.5" aria-hidden="true" />

            {/* Inline Styles */}
            <button
              type="button"
              onClick={() => runExecCommand('bold')}
              title="Bold (Ctrl+B)"
              className={toolbarBtnClass(activeCmds.bold)}
            >
              <Bold className="h-3.5 w-3.5" />
            </button>
            <button
              type="button"
              onClick={() => runExecCommand('italic')}
              title="Italic (Ctrl+I)"
              className={toolbarBtnClass(activeCmds.italic)}
            >
              <Italic className="h-3.5 w-3.5" />
            </button>
            <button
              type="button"
              onClick={() => runExecCommand('underline')}
              title="Underline (Ctrl+U)"
              className={toolbarBtnClass(activeCmds.underline)}
            >
              <Underline className="h-3.5 w-3.5" />
            </button>
            <button
              type="button"
              onClick={() => runExecCommand('strikeThrough')}
              title="Strikethrough"
              className={toolbarBtnClass(activeCmds.strike)}
            >
              <Strikethrough className="h-3.5 w-3.5" />
            </button>

            <span className="h-4 w-px bg-slate-200 mx-0.5" aria-hidden="true" />

            {/* Lists */}
            <button
              type="button"
              onClick={() => runExecCommand('insertUnorderedList')}
              title="Bullet list"
              className={toolbarBtnClass(activeCmds.ul)}
            >
              <List className="h-3.5 w-3.5" />
            </button>
            <button
              type="button"
              onClick={() => runExecCommand('insertOrderedList')}
              title="Numbered list"
              className={toolbarBtnClass(activeCmds.ol)}
            >
              <ListOrdered className="h-3.5 w-3.5" />
            </button>

            <span className="h-4 w-px bg-slate-200 mx-0.5" aria-hidden="true" />

            {/* Horizontal Align */}
            {(
              [
                { id: 'left', Icon: AlignLeft, label: 'Align left' },
                { id: 'center', Icon: AlignCenter, label: 'Align center' },
                { id: 'right', Icon: AlignRight, label: 'Align right' },
              ] as const
            ).map(({ id, Icon, label }) => (
              <button
                key={id}
                type="button"
                onClick={() => updateFormat({ align: id })}
                title={label}
                className={`inline-flex h-6 w-6 items-center justify-center rounded cursor-pointer ${
                  (format.align ?? 'left') === id
                    ? 'bg-[#ECFDF5] text-[#065F46]'
                    : 'text-slate-600 hover:bg-slate-200/80 hover:text-slate-900'
                }`}
              >
                <Icon className="h-3.5 w-3.5" />
              </button>
            ))}

            {/* Vertical Align */}
            {(
              [
                { id: 'top', Icon: AlignVerticalJustifyStart, label: 'Align top' },
                { id: 'middle', Icon: AlignVerticalJustifyCenter, label: 'Align middle' },
                { id: 'bottom', Icon: AlignVerticalJustifyEnd, label: 'Align bottom' },
              ] as const
            ).map(({ id, Icon, label }) => (
              <button
                key={id}
                type="button"
                onClick={() => updateFormat({ valign: id })}
                title={label}
                className={`inline-flex h-6 w-6 items-center justify-center rounded cursor-pointer ${
                  (format.valign ?? 'top') === id
                    ? 'bg-[#ECFDF5] text-[#065F46]'
                    : 'text-slate-600 hover:bg-slate-200/80 hover:text-slate-900'
                }`}
              >
                <Icon className="h-3.5 w-3.5" />
              </button>
            ))}

            <span className="h-4 w-px bg-slate-200 mx-0.5" aria-hidden="true" />

            {/* Text Color Popover */}
            <div className="relative">
              <button
                type="button"
                onClick={() =>
                  setOpenPopover((p) => (p === 'textColor' ? null : 'textColor'))
                }
                title="Text color"
                className="inline-flex h-6 w-6 items-center justify-center rounded text-slate-600 hover:bg-slate-200/80 hover:text-slate-900 cursor-pointer"
              >
                <Palette className="h-3.5 w-3.5" />
              </button>
              {openPopover === 'textColor' && (
                <div className="absolute right-0 sm:left-0 top-full mt-1 z-40 w-44 rounded-lg border border-slate-200 bg-white p-2 shadow-xl">
                  <div className="text-[10px] font-semibold uppercase tracking-wider text-slate-400 mb-1.5">
                    Text color
                  </div>
                  <div className="grid grid-cols-4 gap-1.5">
                    {TEXT_COLOR_SWATCHES.map((c) => (
                      <button
                        key={c.label}
                        type="button"
                        onClick={() => applyTextColor(c.value)}
                        title={c.label}
                        className="flex h-7 items-center justify-center rounded-md border border-slate-200 hover:scale-105 transition-transform cursor-pointer"
                        style={{ backgroundColor: c.swatch }}
                        aria-label={`Text color ${c.label}`}
                      >
                        {c.value === (format.textColor ?? '') && (
                          <Check className="h-3.5 w-3.5 text-white drop-shadow" />
                        )}
                      </button>
                    ))}
                  </div>
                </div>
              )}
            </div>

            {/* Card Background Tint Popover */}
            <div className="relative">
              <button
                type="button"
                onClick={() =>
                  setOpenPopover((p) => (p === 'bgColor' ? null : 'bgColor'))
                }
                title="Card background color"
                className="inline-flex h-6 w-6 items-center justify-center rounded text-slate-600 hover:bg-slate-200/80 hover:text-slate-900 cursor-pointer"
              >
                <PaintBucket className="h-3.5 w-3.5" />
              </button>
              {openPopover === 'bgColor' && (
                <div className="absolute right-0 top-full mt-1 z-40 w-44 rounded-lg border border-slate-200 bg-white p-2 shadow-xl">
                  <div className="text-[10px] font-semibold uppercase tracking-wider text-slate-400 mb-1.5">
                    Card tint
                  </div>
                  <div className="space-y-1">
                    {CARD_BG_PRESETS.map((bg) => (
                      <button
                        key={bg.id}
                        type="button"
                        onClick={() => {
                          updateFormat({ bgColor: bg.id });
                          setOpenPopover(null);
                        }}
                        className={`flex w-full items-center gap-2 rounded-md px-2 py-1 text-[11px] hover:bg-slate-100 cursor-pointer ${
                          (format.bgColor ?? 'default') === bg.id
                            ? 'font-semibold text-[#065F46]'
                            : 'text-slate-700'
                        }`}
                      >
                        <span
                          className="h-3.5 w-3.5 rounded border border-slate-300 shrink-0"
                          style={{ backgroundColor: bg.swatch }}
                        />
                        <span className="truncate">{bg.label}</span>
                        {(format.bgColor ?? 'default') === bg.id && (
                          <Check className="h-3 w-3 ml-auto text-[#0D6E52]" />
                        )}
                      </button>
                    ))}
                  </div>
                </div>
              )}
            </div>

            <button
              type="button"
              onClick={handleClearFormatting}
              title="Clear formatting"
              className="inline-flex h-6 w-6 items-center justify-center rounded text-slate-600 hover:bg-slate-200/80 hover:text-slate-900 cursor-pointer"
            >
              <RemoveFormatting className="h-3.5 w-3.5" />
            </button>

            <button
              type="button"
              onClick={() => {
                commitEditorDom();
                onStopEdit();
              }}
              className="ml-auto inline-flex h-6 items-center gap-1 rounded bg-[#0D6E52] px-2 text-[11px] font-semibold text-white hover:bg-[#0A5842] cursor-pointer"
            >
              <Check className="h-3 w-3" />
              Done
            </button>
          </div>
        )}

        {/* Text Area */}
        <div
          onClick={() => {
            if (!readOnly && !isEditing) onStartEdit();
          }}
          className={`flex flex-1 min-h-0 flex-col overflow-y-auto p-3 sm:p-4 grid-scroll ${
            readOnly ? 'cursor-default' : 'cursor-text'
          } ${valignClass}`}
        >
          {isEditing && !readOnly ? (
            <div
              key="editor"
              ref={editorRef}
              contentEditable
              suppressContentEditableWarning
              role="textbox"
              aria-multiline="true"
              aria-label={textBox.title || 'Dashboard text box editor'}
              onInput={() => {
                commitEditorDom();
                refreshActiveCmds();
              }}
              onKeyUp={refreshActiveCmds}
              onMouseUp={refreshActiveCmds}
              onPaste={(e) => {
                // Insert plain text safely so pasted HTML never introduces unsafe markup
                e.preventDefault();
                const plain = e.clipboardData.getData('text/plain');
                document.execCommand('insertText', false, plain);
                commitEditorDom();
                refreshActiveCmds();
              }}
              onKeyDown={(e) => {
                if (e.key === 'Escape') {
                  e.preventDefault();
                  e.stopPropagation();
                  commitEditorDom();
                  onStopEdit();
                }
              }}
              style={bodyStyle}
              className={`min-h-[96px] w-full outline-none text-slate-800 [&_h1]:text-[1.45em] [&_h1]:font-bold [&_h1]:leading-snug [&_h1]:tracking-tight [&_h1]:mb-1 [&_h2]:text-[1.2em] [&_h2]:font-semibold [&_h2]:leading-snug [&_h2]:mb-1 [&_p]:min-h-[1.3em] [&_ul]:list-disc [&_ul]:pl-5 [&_ul]:my-1 [&_ul]:max-w-full [&_ol]:list-decimal [&_ol]:pl-5 [&_ol]:my-1 [&_ol]:max-w-full [&_li]:my-0.5 [&_strong]:font-bold [&_b]:font-bold [&_em]:italic [&_i]:italic [&_u]:underline [&_s]:line-through [&_strike]:line-through ${getEditorListAlignClass(format.align)} ${sizeClass} ${alignClass}`}
            />
          ) : hasContent ? (
            <div
              key="viewer"
              style={bodyStyle}
              className={`w-full text-slate-800 ${sizeClass} ${alignClass}`}
            >
              {renderBlocksReact(textBox)}
            </div>
          ) : readOnly ? null : (
            <div
              key="empty"
              className="flex flex-1 flex-col items-center justify-center text-center text-xs text-slate-400 select-none"
            >
              <p>Click to add text and formatting…</p>
            </div>
          )}
        </div>
      </div>
    );
  },
);
