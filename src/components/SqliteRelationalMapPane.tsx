import {
  KeyRound,
  LayoutGrid,
  Link2,
  Maximize2,
  Minus,
  Pencil,
  Play,
  Plus,
  Table2,
} from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import type { SqliteTableInfo } from '../spreadsheet/sqliteClient';

interface SqliteRelationalMapPaneProps {
  tables: SqliteTableInfo[];
  onQueryTable: (tableName: string) => void;
  onEditTable: (tableName: string) => void;
}

interface NodePos {
  x: number;
  y: number;
}

interface RelationEdge {
  id: string;
  fromTable: string;
  fromCol: string;
  toTable: string;
  toCol: string;
  kind: 'fk' | 'inferred';
}

const CARD_WIDTH = 228;
const CARD_HEADER_H = 38;
const ROW_H = 26;
const CARD_PAD_Y = 6;
const COL_GAP = 86;
const ROW_GAP = 28;
const CANVAS_PAD = 36;

function estimateCardHeight(table: SqliteTableInfo): number {
  const rowCount = Math.max(1, table.columns.length);
  return CARD_HEADER_H + CARD_PAD_Y * 2 + rowCount * ROW_H;
}

function getColumnAnchorY(table: SqliteTableInfo, colName: string, nodeY: number): number {
  const idx = table.columns.findIndex((c) => c.name.toLowerCase() === colName.toLowerCase());
  const safeIdx = idx >= 0 ? idx : 0;
  return nodeY + CARD_HEADER_H + CARD_PAD_Y + safeIdx * ROW_H + ROW_H / 2;
}

/**
 * Compute a clean layered layout: parent (referenced) tables on the left,
 * child (referencing) tables to the right, and unrelated tables in a neat grid below.
 */
function computeAutoLayout(
  tables: SqliteTableInfo[],
  edges: RelationEdge[],
): Record<string, NodePos> {
  const positions: Record<string, NodePos> = {};
  if (tables.length === 0) return positions;

  const byName = new Map<string, SqliteTableInfo>();
  for (const t of tables) byName.set(t.name, t);

  const fkEdges = edges.filter((e) => e.kind === 'fk');
  const connectedNames = new Set<string>();
  const childrenOf = new Map<string, Set<string>>();
  const parentsOf = new Map<string, Set<string>>();

  for (const e of fkEdges) {
    if (e.fromTable === e.toTable) continue;
    connectedNames.add(e.fromTable);
    connectedNames.add(e.toTable);
    if (!childrenOf.has(e.toTable)) childrenOf.set(e.toTable, new Set());
    childrenOf.get(e.toTable)!.add(e.fromTable);
    if (!parentsOf.has(e.fromTable)) parentsOf.set(e.fromTable, new Set());
    parentsOf.get(e.fromTable)!.add(e.toTable);
  }

  // Assign topological column depth (0 = root parent table)
  const depth = new Map<string, number>();
  const roots = Array.from(connectedNames).filter(
    (name) => (parentsOf.get(name)?.size ?? 0) === 0,
  );
  const queue: string[] = roots.length > 0 ? [...roots] : Array.from(connectedNames).slice(0, 1);
  for (const r of queue) depth.set(r, 0);

  let guard = 0;
  while (queue.length > 0 && guard < 200) {
    guard++;
    const cur = queue.shift()!;
    const curD = depth.get(cur) ?? 0;
    const kids = childrenOf.get(cur);
    if (!kids) continue;
    kids.forEach((kid) => {
      const nextD = Math.min(curD + 1, 5);
      if (!depth.has(kid) || (depth.get(kid) ?? 0) < nextD) {
        depth.set(kid, nextD);
        queue.push(kid);
      }
    });
  }

  // Ensure every connected table gets a column
  connectedNames.forEach((name) => {
    if (!depth.has(name)) depth.set(name, 0);
  });

  // Group connected tables by column depth
  const columns = new Map<number, SqliteTableInfo[]>();
  let maxDepth = -1;
  for (const t of tables) {
    if (!connectedNames.has(t.name)) continue;
    const d = depth.get(t.name) ?? 0;
    if (d > maxDepth) maxDepth = d;
    if (!columns.has(d)) columns.set(d, []);
    columns.get(d)!.push(t);
  }

  let maxConnectedBottom = CANVAS_PAD;
  for (let d = 0; d <= maxDepth; d++) {
    const colTables = columns.get(d) ?? [];
    colTables.sort((a, b) => a.name.localeCompare(b.name));
    let y = CANVAS_PAD;
    const x = CANVAS_PAD + d * (CARD_WIDTH + COL_GAP);
    for (const t of colTables) {
      positions[t.name] = { x, y };
      y += estimateCardHeight(t) + ROW_GAP;
    }
    if (y > maxConnectedBottom) maxConnectedBottom = y;
  }

  // Lay out unconnected tables neatly in rows
  const unconnected = tables
    .filter((t) => !connectedNames.has(t.name))
    .sort((a, b) => a.name.localeCompare(b.name));

  if (unconnected.length > 0) {
    const colsPerRow = Math.max(2, Math.min(3, Math.ceil(Math.sqrt(unconnected.length))));
    const startY = connectedNames.size > 0 ? maxConnectedBottom + 16 : CANVAS_PAD;
    let curY = startY;
    let rowMaxH = 0;

    unconnected.forEach((t, idx) => {
      const colIdx = idx % colsPerRow;
      if (colIdx === 0 && idx > 0) {
        curY += rowMaxH + ROW_GAP;
        rowMaxH = 0;
      }
      positions[t.name] = {
        x: CANVAS_PAD + colIdx * (CARD_WIDTH + COL_GAP),
        y: curY,
      };
      const h = estimateCardHeight(t);
      if (h > rowMaxH) rowMaxH = h;
    });
  }

  return positions;
}

export const SqliteRelationalMapPane: React.FC<SqliteRelationalMapPaneProps> = ({
  tables,
  onQueryTable,
  onEditTable,
}) => {
  const realTables = useMemo(() => tables.filter((t) => t.type === 'table'), [tables]);
  const [showInferred, setShowInferred] = useState(false);
  const [positions, setPositions] = useState<Record<string, NodePos>>({});
  const [zoom, setZoom] = useState(1);
  const [pan, setPan] = useState<NodePos>({ x: 0, y: 0 });
  const [hoveredTable, setHoveredTable] = useState<string | null>(null);
  const [selectedTable, setSelectedTable] = useState<string | null>(null);
  const [hoveredEdgeId, setHoveredEdgeId] = useState<string | null>(null);

  const viewportRef = useRef<HTMLDivElement>(null);
  const didDragRef = useRef(false);
  const dragRef = useRef<
    | {
        mode: 'node';
        tableName: string;
        startClientX: number;
        startClientY: number;
        originX: number;
        originY: number;
        pointerId: number;
      }
    | {
        mode: 'pan';
        startClientX: number;
        startClientY: number;
        originX: number;
        originY: number;
        pointerId: number;
      }
    | null
  >(null);

  // Build explicit FK edges + optional inferred same-name column matches
  const allEdges = useMemo<RelationEdge[]>(() => {
    const out: RelationEdge[] = [];
    const byLowerName = new Map<string, SqliteTableInfo>();
    for (const t of realTables) byLowerName.set(t.name.toLowerCase(), t);

    const fkPairs = new Set<string>();
    const seenEdgeIds = new Set<string>();

    for (const t of realTables) {
      for (const col of t.columns) {
        if (!col.references) continue;
        const parent = byLowerName.get(col.references.table.toLowerCase());
        if (!parent) continue;
        const parentCol =
          parent.columns.find(
            (pc) => pc.name.toLowerCase() === col.references!.column.toLowerCase(),
          ) ?? parent.columns[0];
        if (!parentCol) continue;
        const id = `fk:${t.name}.${col.name}->${parent.name}.${parentCol.name}`;
        if (seenEdgeIds.has(id)) continue;
        seenEdgeIds.add(id);
        out.push({
          id,
          fromTable: t.name,
          fromCol: col.name,
          toTable: parent.name,
          toCol: parentCol.name,
          kind: 'fk',
        });
        fkPairs.add(`${t.name.toLowerCase()}.${col.name.toLowerCase()}->${parent.name.toLowerCase()}.${parentCol.name.toLowerCase()}`);
        fkPairs.add(`${parent.name.toLowerCase()}.${parentCol.name.toLowerCase()}->${t.name.toLowerCase()}.${col.name.toLowerCase()}`);
      }
    }

    if (showInferred) {
      const seenInferred = new Set<string>();
      for (let i = 0; i < realTables.length; i++) {
        const a = realTables[i];
        for (let j = i + 1; j < realTables.length; j++) {
          const b = realTables[j];
          for (const colA of a.columns) {
            const lower = colA.name.toLowerCase();
            // Skip generic "id" auto-PK collisions unless explicitly linked
            if (lower === 'id' || lower === 'created_at' || lower === 'updated_at') continue;
            const colB = b.columns.find((c) => c.name.toLowerCase() === lower);
            if (!colB) continue;
            const key1 = `${a.name.toLowerCase()}.${lower}->${b.name.toLowerCase()}.${lower}`;
            if (fkPairs.has(key1) || seenInferred.has(key1)) continue;
            seenInferred.add(key1);
            out.push({
              id: `inf:${a.name}.${colA.name}--${b.name}.${colB.name}`,
              fromTable: a.name,
              fromCol: colA.name,
              toTable: b.name,
              toCol: colB.name,
              kind: 'inferred',
            });
          }
        }
      }
    }

    return out;
  }, [realTables, showInferred]);

  const fkCount = useMemo(() => allEdges.filter((e) => e.kind === 'fk').length, [allEdges]);

  // Populate initial layout and add newly created tables without clobbering user drags
  useEffect(() => {
    setPositions((prev) => {
      const existingNames = new Set(realTables.map((t) => t.name));
      const needsFull =
        Object.keys(prev).length === 0 || realTables.some((t) => !prev[t.name]);
      if (!needsFull) {
        // Prune removed tables
        const cleaned: Record<string, NodePos> = {};
        let changed = false;
        for (const [k, v] of Object.entries(prev)) {
          if (existingNames.has(k)) cleaned[k] = v;
          else changed = true;
        }
        return changed ? cleaned : prev;
      }
      const auto = computeAutoLayout(realTables, allEdges);
      const merged: Record<string, NodePos> = {};
      for (const t of realTables) {
        merged[t.name] = prev[t.name] ?? auto[t.name] ?? { x: CANVAS_PAD, y: CANVAS_PAD };
      }
      return merged;
    });
  }, [realTables, allEdges]);

  // Keep focus states valid if tables are renamed or deleted
  useEffect(() => {
    const names = new Set(realTables.map((t) => t.name));
    setSelectedTable((cur) => (cur && names.has(cur) ? cur : null));
    setHoveredTable((cur) => (cur && names.has(cur) ? cur : null));
  }, [realTables]);

  // Attach non-passive wheel listener so Ctrl/Cmd+scroll zooms the map instead of the page
  useEffect(() => {
    const el = viewportRef.current;
    if (!el) return;
    const onWheel = (e: WheelEvent) => {
      if (!e.ctrlKey && !e.metaKey) return;
      e.preventDefault();
      const factor = e.deltaY < 0 ? 1.08 : 0.92;
      setZoom((z) => Math.max(0.45, Math.min(1.6, Number((z * factor).toFixed(2)))));
    };
    el.addEventListener('wheel', onWheel, { passive: false });
    return () => el.removeEventListener('wheel', onWheel);
  }, [realTables.length]);

  const handleAutoArrange = () => {
    setPositions(computeAutoLayout(realTables, allEdges));
    setZoom(1);
    setPan({ x: 0, y: 0 });
  };

  const handlePointerMove = (e: React.PointerEvent) => {
    const d = dragRef.current;
    if (!d || e.pointerId !== d.pointerId) return;
    const rawDx = e.clientX - d.startClientX;
    const rawDy = e.clientY - d.startClientY;
    if (Math.hypot(rawDx, rawDy) > 3) {
      didDragRef.current = true;
    }
    if (d.mode === 'node') {
      const dx = rawDx / zoom;
      const dy = rawDy / zoom;
      setPositions((prev) => ({
        ...prev,
        [d.tableName]: {
          x: Math.max(0, Math.round(d.originX + dx)),
          y: Math.max(0, Math.round(d.originY + dy)),
        },
      }));
    } else {
      setPan({ x: d.originX + rawDx, y: d.originY + rawDy });
    }
  };

  const handlePointerUp = (e: React.PointerEvent) => {
    const d = dragRef.current;
    if (d && e.pointerId === d.pointerId) {
      try {
        (e.currentTarget as HTMLElement).releasePointerCapture(d.pointerId);
      } catch {
        // Ignore if capture was already released
      }
      dragRef.current = null;
    }
  };

  // Compute SVG canvas size to comfortably enclose all nodes + curves
  const canvasSize = useMemo(() => {
    let maxW = 760;
    let maxH = 440;
    for (const t of realTables) {
      const p = positions[t.name];
      if (!p) continue;
      maxW = Math.max(maxW, p.x + CARD_WIDTH + 120);
      maxH = Math.max(maxH, p.y + estimateCardHeight(t) + 120);
    }
    return { width: maxW, height: maxH };
  }, [realTables, positions]);

  const activeFocusTable = selectedTable ?? hoveredTable;
  const activeEdge = useMemo(
    () => allEdges.find((e) => e.id === hoveredEdgeId) ?? null,
    [allEdges, hoveredEdgeId],
  );

  // Determine which tables/columns are highlighted by focus state
  const highlightedTables = useMemo(() => {
    if (activeEdge) {
      return new Set([activeEdge.fromTable, activeEdge.toTable]);
    }
    if (!activeFocusTable) return null;
    const set = new Set([activeFocusTable]);
    for (const e of allEdges) {
      if (e.fromTable === activeFocusTable) set.add(e.toTable);
      if (e.toTable === activeFocusTable) set.add(e.fromTable);
    }
    return set;
  }, [activeFocusTable, activeEdge, allEdges]);

  const byName = useMemo(() => {
    const m = new Map<string, SqliteTableInfo>();
    for (const t of realTables) m.set(t.name, t);
    return m;
  }, [realTables]);

  if (realTables.length === 0) {
    return (
      <div className="flex flex-1 flex-col items-center justify-center p-8 text-center text-xs text-slate-500">
        <Table2 className="h-7 w-7 text-slate-300 mb-2" />
        <p className="font-semibold text-slate-700">No tables yet</p>
        <p className="mt-1 max-w-xs">
          Create two or more tables and check <span className="font-medium">Relational</span> on a
          field to visualize how they connect.
        </p>
      </div>
    );
  }

  return (
    <div className="flex flex-1 flex-col min-h-0 overflow-hidden bg-slate-50">
      {/* Toolbar */}
      <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 bg-white px-3 py-2 shrink-0">
        <div className="flex flex-wrap items-center gap-3 text-[11px] text-slate-600">
          <span className="font-semibold text-slate-800 tabular-nums">
            {realTables.length} {realTables.length === 1 ? 'table' : 'tables'} · {fkCount}{' '}
            {fkCount === 1 ? 'relation' : 'relations'}
          </span>
          <span className="inline-flex items-center gap-1.5">
            <span className="inline-block h-0.5 w-4 bg-[#0D6E52] rounded-full" />
            Foreign key
          </span>
          <label className="inline-flex items-center gap-1.5 cursor-pointer select-none">
            <input
              type="checkbox"
              checked={showInferred}
              onChange={(e) => setShowInferred(e.target.checked)}
              className="h-3.5 w-3.5 rounded border-slate-300 accent-[#0D6E52]"
            />
            <span className="inline-flex items-center gap-1">
              <span className="inline-block h-0 w-4 border-t border-dashed border-slate-400" />
              Name matches
            </span>
          </label>
        </div>

        <div className="flex items-center gap-1.5 shrink-0">
          <button
            type="button"
            onClick={handleAutoArrange}
            className="inline-flex h-7 items-center gap-1 rounded-md border border-slate-200 bg-white px-2 text-[11px] font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#065F46] cursor-pointer"
            title="Auto-arrange tables"
          >
            <LayoutGrid className="h-3 w-3" />
            <span className="hidden sm:inline">Arrange</span>
          </button>
          <div className="inline-flex items-center rounded-md border border-slate-200 bg-white overflow-hidden">
            <button
              type="button"
              onClick={() => setZoom((z) => Math.max(0.45, Number((z - 0.1).toFixed(2))))}
              className="inline-flex h-7 w-7 items-center justify-center text-slate-600 hover:bg-slate-50 cursor-pointer"
              title="Zoom out"
              aria-label="Zoom out"
            >
              <Minus className="h-3 w-3" />
            </button>
            <span className="px-1.5 text-[11px] font-mono text-slate-600 tabular-nums border-x border-slate-200">
              {Math.round(zoom * 100)}%
            </span>
            <button
              type="button"
              onClick={() => setZoom((z) => Math.min(1.6, Number((z + 0.1).toFixed(2))))}
              className="inline-flex h-7 w-7 items-center justify-center text-slate-600 hover:bg-slate-50 cursor-pointer"
              title="Zoom in"
              aria-label="Zoom in"
            >
              <Plus className="h-3 w-3" />
            </button>
            <button
              type="button"
              onClick={() => {
                setZoom(1);
                setPan({ x: 0, y: 0 });
              }}
              className="inline-flex h-7 w-7 items-center justify-center text-slate-600 hover:bg-slate-50 border-l border-slate-200 cursor-pointer"
              title="Reset zoom and pan"
              aria-label="Reset zoom and pan"
            >
              <Maximize2 className="h-3 w-3" />
            </button>
          </div>
        </div>
      </div>

      {/* Subtle hint when no explicit FKs exist yet */}
      {fkCount === 0 && (
        <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 bg-[#ECFDF5]/60 px-3 py-1.5 text-[11px] text-[#065F46] shrink-0">
          <span className="inline-flex items-center gap-1.5">
            <Link2 className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />
            No foreign key links yet — check <strong>Relational</strong> when creating or adding a
            field to connect tables.
          </span>
          {!showInferred && realTables.length > 1 && (
            <button
              type="button"
              onClick={() => setShowInferred(true)}
              className="font-semibold text-[#0D6E52] hover:underline cursor-pointer shrink-0"
            >
              Show shared column names
            </button>
          )}
        </div>
      )}

      {/* Interactive Canvas */}
      <div
        ref={viewportRef}
        onPointerMove={handlePointerMove}
        onPointerUp={handlePointerUp}
        onPointerCancel={handlePointerUp}
        onPointerDown={(e) => {
          if (e.target === e.currentTarget || (e.target as HTMLElement).dataset.mapBg === 'true') {
            setSelectedTable(null);
            didDragRef.current = false;
            try {
              e.currentTarget.setPointerCapture(e.pointerId);
            } catch {
              // Ignore pointer capture errors
            }
            dragRef.current = {
              mode: 'pan',
              startClientX: e.clientX,
              startClientY: e.clientY,
              originX: pan.x,
              originY: pan.y,
              pointerId: e.pointerId,
            };
          }
        }}
        className="relative flex-1 min-h-0 overflow-hidden cursor-grab active:cursor-grabbing select-none"
        style={{
          backgroundImage: 'radial-gradient(circle, rgba(148,163,184,0.3) 1px, transparent 1px)',
          backgroundSize: '20px 20px',
        }}
      >
        <div
          data-map-bg="true"
          style={{
            width: canvasSize.width,
            height: canvasSize.height,
            transform: `translate(${pan.x}px, ${pan.y}px) scale(${zoom})`,
            transformOrigin: '0 0',
          }}
          className="relative"
        >
          {/* SVG Relationship Connector Layer */}
          <svg
            data-map-bg="true"
            width={canvasSize.width}
            height={canvasSize.height}
            className="absolute inset-0 pointer-events-none"
          >
            <defs>
              <marker
                id="sql-rel-arrow-fk"
                viewBox="0 0 10 10"
                refX="8.5"
                refY="5"
                markerWidth="6.5"
                markerHeight="6.5"
                orient="auto-start-reverse"
              >
                <path d="M 0 1 L 10 5 L 0 9 z" fill="#0D6E52" />
              </marker>
              <marker
                id="sql-rel-arrow-dim"
                viewBox="0 0 10 10"
                refX="8.5"
                refY="5"
                markerWidth="6"
                markerHeight="6"
                orient="auto-start-reverse"
              >
                <path d="M 0 1 L 10 5 L 0 9 z" fill="#94A3B8" />
              </marker>
            </defs>

            {allEdges.map((edge) => {
              const fromTbl = byName.get(edge.fromTable);
              const toTbl = byName.get(edge.toTable);
              const fromPos = positions[edge.fromTable];
              const toPos = positions[edge.toTable];
              if (!fromTbl || !toTbl || !fromPos || !toPos) return null;

              const y1 = getColumnAnchorY(fromTbl, edge.fromCol, fromPos.y);
              const y2 = getColumnAnchorY(toTbl, edge.toCol, toPos.y);

              let path = '';
              let startX = fromPos.x;
              let endX = toPos.x;

              if (edge.fromTable === edge.toTable) {
                // Self-referencing loop on the right side of the card (handle identical column)
                startX = fromPos.x + CARD_WIDTH;
                endX = toPos.x + CARD_WIDTH;
                const loopX = startX + 44;
                const c1y = y1 === y2 ? y1 - 24 : y1;
                const c2y = y1 === y2 ? y2 + 24 : y2;
                path = `M ${startX} ${y1} C ${loopX} ${c1y}, ${loopX} ${c2y}, ${endX} ${y2}`;
              } else {
                const fromCenterX = fromPos.x + CARD_WIDTH / 2;
                const toCenterX = toPos.x + CARD_WIDTH / 2;
                const goingLeft = toCenterX < fromCenterX;
                startX = goingLeft ? fromPos.x : fromPos.x + CARD_WIDTH;
                endX = goingLeft ? toPos.x + CARD_WIDTH : toPos.x;
                const dx = Math.max(46, Math.abs(endX - startX) * 0.5);
                const c1x = goingLeft ? startX - dx : startX + dx;
                const c2x = goingLeft ? endX + dx : endX - dx;
                path = `M ${startX} ${y1} C ${c1x} ${y1}, ${c2x} ${y2}, ${endX} ${y2}`;
              }

              const isEdgeFocused =
                hoveredEdgeId === edge.id ||
                (activeFocusTable !== null &&
                  (edge.fromTable === activeFocusTable || edge.toTable === activeFocusTable));
              const isDimmed =
                (hoveredEdgeId !== null && hoveredEdgeId !== edge.id) ||
                (hoveredEdgeId === null && activeFocusTable !== null && !isEdgeFocused);

              const isFk = edge.kind === 'fk';
              const strokeColor = isFk
                ? isDimmed
                  ? '#94A3B8'
                  : '#0D6E52'
                : isEdgeFocused
                  ? '#64748B'
                  : '#94A3B8';

              return (
                <g key={edge.id} style={{ opacity: isDimmed ? 0.25 : 1 }}>
                  {/* Wide invisible hit target for easy hover */}
                  <path
                    d={path}
                    fill="none"
                    stroke="transparent"
                    strokeWidth={14}
                    className="pointer-events-auto cursor-pointer"
                    onMouseEnter={() => setHoveredEdgeId(edge.id)}
                    onMouseLeave={() => setHoveredEdgeId(null)}
                  />
                  <path
                    d={path}
                    fill="none"
                    stroke={strokeColor}
                    strokeWidth={isEdgeFocused ? 2.5 : isFk ? 2 : 1.5}
                    strokeDasharray={isFk ? undefined : '5 4'}
                    markerEnd={
                      isFk
                        ? isDimmed
                          ? 'url(#sql-rel-arrow-dim)'
                          : 'url(#sql-rel-arrow-fk)'
                        : undefined
                    }
                  />
                  <circle cx={startX} cy={y1} r={3.5} fill={strokeColor} />
                  {!isFk && <circle cx={endX} cy={y2} r={3} fill={strokeColor} />}
                </g>
              );
            })}
          </svg>

          {/* Draggable Table Cards */}
          {realTables.map((table) => {
            const pos = positions[table.name] ?? { x: CANVAS_PAD, y: CANVAS_PAD };
            const isDimmed = highlightedTables !== null && !highlightedTables.has(table.name);
            const isSelected = selectedTable === table.name;

            return (
              <div
                key={table.name}
                style={{
                  left: pos.x,
                  top: pos.y,
                  width: CARD_WIDTH,
                  opacity: isDimmed ? 0.35 : 1,
                }}
                onMouseEnter={() => setHoveredTable(table.name)}
                onMouseLeave={() => setHoveredTable(null)}
                onClick={(e) => {
                  e.stopPropagation();
                  if (didDragRef.current) {
                    didDragRef.current = false;
                    return;
                  }
                  setSelectedTable((cur) => (cur === table.name ? null : table.name));
                }}
                className={`group absolute rounded-lg border bg-white shadow-sm transition-shadow ${
                  isSelected
                    ? 'border-[#0D6E52] ring-2 ring-[#0D6E52]/25 shadow-md z-20'
                    : 'border-slate-200 hover:border-[#0D6E52]/60 hover:shadow-md z-10'
                }`}
              >
                {/* Card Header (drag handle) */}
                <div
                  onPointerDown={(e) => {
                    if ((e.target as HTMLElement).closest('button')) return;
                    e.stopPropagation();
                    didDragRef.current = false;
                    try {
                      viewportRef.current?.setPointerCapture(e.pointerId);
                    } catch {
                      // Ignore pointer capture errors
                    }
                    dragRef.current = {
                      mode: 'node',
                      tableName: table.name,
                      startClientX: e.clientX,
                      startClientY: e.clientY,
                      originX: pos.x,
                      originY: pos.y,
                      pointerId: e.pointerId,
                    };
                  }}
                  style={{ height: CARD_HEADER_H }}
                  className="flex items-center justify-between gap-1.5 rounded-t-lg border-b border-slate-200 bg-[#ECFDF5] px-2.5 cursor-grab active:cursor-grabbing"
                >
                  <div className="flex items-center gap-1.5 min-w-0">
                    <Table2 className="h-3.5 w-3.5 text-[#0D6E52] shrink-0" />
                    <span
                      className="truncate text-xs font-bold text-[#065F46] font-mono"
                      title={table.name}
                    >
                      {table.name}
                    </span>
                  </div>
                  <div className="flex items-center gap-0.5 shrink-0">
                    {table.rowCount !== null && (
                      <span className="text-[10px] font-mono text-[#065F46]/70 tabular-nums mr-0.5 group-hover:hidden">
                        {table.rowCount.toLocaleString()}
                      </span>
                    )}
                    <button
                      type="button"
                      onClick={(e) => {
                        e.stopPropagation();
                        onEditTable(table.name);
                      }}
                      className="hidden group-hover:inline-flex h-5 w-5 items-center justify-center rounded text-[#065F46] hover:bg-white/80 cursor-pointer"
                      title={`Edit ${table.name}`}
                      aria-label={`Edit ${table.name}`}
                    >
                      <Pencil className="h-3 w-3" />
                    </button>
                    <button
                      type="button"
                      onClick={(e) => {
                        e.stopPropagation();
                        onQueryTable(table.name);
                      }}
                      className="hidden group-hover:inline-flex h-5 w-5 items-center justify-center rounded text-[#065F46] hover:bg-white/80 cursor-pointer"
                      title={`Query ${table.name}`}
                      aria-label={`Query ${table.name}`}
                    >
                      <Play className="h-3 w-3 fill-current" />
                    </button>
                  </div>
                </div>

                {/* Columns */}
                <div style={{ paddingTop: CARD_PAD_Y, paddingBottom: CARD_PAD_Y }}>
                  {table.columns.length === 0 ? (
                    <div
                      style={{ height: ROW_H }}
                      className="flex items-center px-2.5 text-[11px] italic text-slate-400"
                    >
                      No columns
                    </div>
                  ) : (
                    table.columns.map((col) => {
                      const isColInActiveEdge =
                        activeEdge !== null &&
                        ((activeEdge.fromTable === table.name && activeEdge.fromCol === col.name) ||
                          (activeEdge.toTable === table.name && activeEdge.toCol === col.name));
                      const hasFk = Boolean(col.references);

                      return (
                        <div
                          key={col.name}
                          style={{ height: ROW_H }}
                          className={`flex items-center justify-between gap-2 px-2.5 text-[11px] ${
                            isColInActiveEdge
                              ? 'bg-[#ECFDF5] text-[#065F46]'
                              : hasFk
                                ? 'text-slate-800'
                                : 'text-slate-700'
                          }`}
                        >
                          <span className="flex items-center gap-1.5 min-w-0 font-mono">
                            {col.pk ? (
                              <KeyRound
                                className="h-3 w-3 shrink-0 text-amber-500"
                                aria-label="Primary key"
                              />
                            ) : hasFk ? (
                              <Link2
                                className="h-3 w-3 shrink-0 text-[#0D6E52]"
                                aria-label="Foreign key"
                              />
                            ) : (
                              <span className="w-3 shrink-0" />
                            )}
                            <span
                              className={`truncate ${col.pk || hasFk ? 'font-semibold' : ''}`}
                              title={
                                col.references
                                  ? `${col.name} → ${col.references.table}.${col.references.column}`
                                  : col.name
                              }
                            >
                              {col.name}
                            </span>
                          </span>
                          <span className="shrink-0 text-[10px] font-mono text-slate-400 uppercase">
                            {col.type}
                          </span>
                        </div>
                      );
                    })
                  )}
                </div>
              </div>
            );
          })}
        </div>

        {/* Floating relation status pill when hovering an edge */}
        {activeEdge && (
          <div className="pointer-events-none absolute bottom-3 left-1/2 -translate-x-1/2 z-30 inline-flex items-center gap-1.5 rounded-full border border-slate-200 bg-white px-3 py-1.5 text-[11px] font-mono shadow-lg text-slate-800">
            <Link2 className="h-3 w-3 text-[#0D6E52]" />
            <span className="font-semibold">
              {activeEdge.fromTable}.{activeEdge.fromCol}
            </span>
            <span className="text-slate-400">
              {activeEdge.kind === 'fk' ? '→' : '↔'}
            </span>
            <span className="font-semibold">
              {activeEdge.toTable}.{activeEdge.toCol}
            </span>
            {activeEdge.kind === 'inferred' && (
              <span className="font-sans text-[10px] text-slate-500">(shared name)</span>
            )}
          </div>
        )}
      </div>

      {/* Footer */}
      <div className="flex items-center justify-between gap-2 border-t border-slate-200 bg-white px-3 py-1.5 text-[11px] text-slate-500 shrink-0">
        <span>Drag tables to arrange · Click a table to highlight its links</span>
        <span className="hidden sm:inline">Drag empty canvas to pan · Ctrl/Cmd + scroll to zoom</span>
      </div>
    </div>
  );
};
