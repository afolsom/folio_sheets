import {
  getTableColumnDropdown,
  getTableColumnFields,
  isTableColumnCalculated,
} from './tableUtils';
import type {
  CustomDataEntryForm,
  CustomFormInput,
  CustomFormTableBinding,
  CustomFormTargetField,
  SheetData,
  SheetTable,
  WorkbookData,
} from './types';

export interface ResolvedWorkbookTable {
  sheet: SheetData;
  table: SheetTable;
}

export interface ResolvedTargetField {
  target: CustomFormTargetField;
  sheet: SheetData;
  table: SheetTable;
  col: number;
  fieldName: string;
  isCalculated: boolean;
  boundDropdownId?: string;
}

export function createCustomFormId(prefix = 'cform'): string {
  return `${prefix}-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 7)}`;
}

export function targetFieldKey(t: Pick<CustomFormTargetField, 'sheetId' | 'tableId' | 'col'>): string {
  return `${t.sheetId}::${t.tableId}::${t.col}`;
}

export function tableBindingKey(b: Pick<CustomFormTableBinding, 'sheetId' | 'tableId'>): string {
  return `${b.sheetId}::${b.tableId}`;
}

export function getAllWorkbookTables(workbook: WorkbookData): ResolvedWorkbookTable[] {
  const out: ResolvedWorkbookTable[] = [];
  for (const sheet of workbook.sheets) {
    for (const table of sheet.tables ?? []) {
      out.push({ sheet, table });
    }
  }
  return out;
}

export function resolveWorkbookTable(
  workbook: WorkbookData,
  binding: CustomFormTableBinding,
): ResolvedWorkbookTable | null {
  const sheet = workbook.sheets.find((s) => s.id === binding.sheetId);
  if (sheet) {
    const exact = sheet.tables?.find((t) => t.id === binding.tableId);
    if (exact) return { sheet, table: exact };
  }
  // Fallback if a table was moved between sheets with the same id
  for (const s of workbook.sheets) {
    const found = s.tables?.find((t) => t.id === binding.tableId);
    if (found) return { sheet: s, table: found };
  }
  return null;
}

export function resolveTargetField(
  workbook: WorkbookData,
  target: CustomFormTargetField,
): ResolvedTargetField | null {
  const resolvedTable = resolveWorkbookTable(workbook, target);
  if (!resolvedTable) return null;
  const { sheet, table } = resolvedTable;
  const fields = getTableColumnFields(table, sheet);
  const byCol = fields.find((f) => f.col === target.col);
  const desiredKey = target.fieldName.trim().toLowerCase();

  let matched = byCol;
  if (!byCol || (desiredKey && byCol.name.trim().toLowerCase() !== desiredKey)) {
    const byName = fields.find((f) => f.name.trim().toLowerCase() === desiredKey);
    if (byName) matched = byName;
  }
  if (!matched) return null;

  return {
    target,
    sheet,
    table,
    col: matched.col,
    fieldName: matched.name,
    isCalculated: isTableColumnCalculated(table, matched.col),
    boundDropdownId: getTableColumnDropdown(table, matched.col),
  };
}

/**
 * Find normalized field names that appear as separate (unlinked) inputs across 2+ distinct tables,
 * so the builder can offer one-click linking.
 */
export function findLinkableMatchingFieldGroups(
  inputs: CustomFormInput[],
): Array<{ key: string; label: string; inputIds: string[]; tableIds: string[] }> {
  const byName = new Map<string, { label: string; inputIds: string[]; tableIds: Set<string> }>();
  for (const input of inputs) {
    // Only inspect inputs targeting a single field name consistently
    const names = new Set(input.targets.map((t) => t.fieldName.trim().toLowerCase()).filter(Boolean));
    if (names.size !== 1) continue;
    const [key] = Array.from(names);
    let bucket = byName.get(key);
    if (!bucket) {
      bucket = {
        label: input.targets[0]?.fieldName.trim() || input.label.trim() || key,
        inputIds: [],
        tableIds: new Set<string>(),
      };
      byName.set(key, bucket);
    }
    bucket.inputIds.push(input.id);
    for (const t of input.targets) {
      bucket.tableIds.add(tableBindingKey(t));
    }
  }
  const groups: Array<{ key: string; label: string; inputIds: string[]; tableIds: string[] }> = [];
  for (const [key, bucket] of byName.entries()) {
    if (bucket.inputIds.length >= 2 && bucket.tableIds.size >= 2) {
      groups.push({
        key,
        label: bucket.label,
        inputIds: bucket.inputIds,
        tableIds: Array.from(bucket.tableIds),
      });
    }
  }
  return groups;
}

/**
 * Merge all unlinked inputs that share the exact same field name (case-insensitive) across
 * multiple tables so the user enters each shared value only once.
 */
export function linkMatchingInputs(inputs: CustomFormInput[]): {
  inputs: CustomFormInput[];
  linkedGroupsCount: number;
} {
  const merged: CustomFormInput[] = [];
  const firstIdxByName = new Map<string, number>();
  const mergedNames = new Set<string>();

  for (const input of inputs) {
    const names = new Set(input.targets.map((t) => t.fieldName.trim().toLowerCase()).filter(Boolean));
    if (names.size !== 1) {
      merged.push(input);
      continue;
    }
    const [key] = Array.from(names);
    const existingIdx = firstIdxByName.get(key);
    if (existingIdx === undefined) {
      firstIdxByName.set(key, merged.length);
      merged.push({ ...input, targets: [...input.targets] });
      continue;
    }
    const primary = merged[existingIdx];
    const seenTargets = new Set(primary.targets.map(targetFieldKey));
    let added = false;
    for (const t of input.targets) {
      const tk = targetFieldKey(t);
      if (!seenTargets.has(tk)) {
        seenTargets.add(tk);
        primary.targets.push(t);
        added = true;
      }
    }
    if (added) {
      mergedNames.add(key);
      if (!primary.dropdownId && input.dropdownId) primary.dropdownId = input.dropdownId;
      if (!primary.required && input.required) primary.required = true;
      if (!primary.placeholder && input.placeholder) primary.placeholder = input.placeholder;
    }
  }

  return { inputs: merged, linkedGroupsCount: mergedNames.size };
}

/**
 * Convert entered form input values into per-table `{ sheetId, tableId, valuesByCol }` payloads.
 */
export function buildCustomFormSubmissionPayloads(
  workbook: WorkbookData,
  form: CustomDataEntryForm,
  valuesByInputId: Record<string, string>,
): Array<{ sheetId: string; tableId: string; values: Record<number, string> }> {
  const payloadMap = new Map<string, { sheetId: string; tableId: string; values: Record<number, string> }>();

  for (const binding of form.tables) {
    const resolvedTable = resolveWorkbookTable(workbook, binding);
    if (!resolvedTable) continue;
    const key = tableBindingKey({ sheetId: resolvedTable.sheet.id, tableId: resolvedTable.table.id });
    if (!payloadMap.has(key)) {
      payloadMap.set(key, {
        sheetId: resolvedTable.sheet.id,
        tableId: resolvedTable.table.id,
        values: {},
      });
    }
  }

  for (const input of form.inputs) {
    const rawVal = valuesByInputId[input.id] ?? '';
    if (rawVal === '') continue;
    for (const target of input.targets) {
      const resolved = resolveTargetField(workbook, target);
      if (!resolved || resolved.isCalculated) continue;
      const key = tableBindingKey({ sheetId: resolved.sheet.id, tableId: resolved.table.id });
      let entry = payloadMap.get(key);
      if (!entry) {
        entry = {
          sheetId: resolved.sheet.id,
          tableId: resolved.table.id,
          values: {},
        };
        payloadMap.set(key, entry);
      }
      entry.values[resolved.col] = rawVal;
    }
  }

  return Array.from(payloadMap.values());
}

/**
 * Sanitize persisted customForms array when loading a .lgrid.json workbook.
 */
export function sanitizeCustomForms(
  raw: unknown,
  validSheetIds: Set<string>,
): CustomDataEntryForm[] {
  if (!Array.isArray(raw)) return [];
  const out: CustomDataEntryForm[] = [];
  const seenIds = new Set<string>();

  for (const item of raw) {
    if (!item || typeof item !== 'object') continue;
    const rec = item as Partial<CustomDataEntryForm>;
    if (typeof rec.id !== 'string' || !rec.id.trim() || seenIds.has(rec.id)) continue;
    if (typeof rec.name !== 'string' || !rec.name.trim()) continue;

    const rawTables = Array.isArray(rec.tables) ? rec.tables : [];
    const seenTables = new Set<string>();
    const tables: CustomFormTableBinding[] = [];
    for (const tb of rawTables) {
      if (!tb || typeof tb !== 'object') continue;
      const sheetId = typeof tb.sheetId === 'string' ? tb.sheetId : '';
      const tableId = typeof tb.tableId === 'string' ? tb.tableId : '';
      if (!sheetId || !tableId || !validSheetIds.has(sheetId)) continue;
      const tk = `${sheetId}::${tableId}`;
      if (seenTables.has(tk)) continue;
      seenTables.add(tk);
      tables.push({ sheetId, tableId });
    }
    if (tables.length === 0) continue;

    const rawInputs = Array.isArray(rec.inputs) ? rec.inputs : [];
    const seenInputIds = new Set<string>();
    const inputs: CustomFormInput[] = [];
    for (const inp of rawInputs) {
      if (!inp || typeof inp !== 'object') continue;
      const ir = inp as Partial<CustomFormInput>;
      if (typeof ir.id !== 'string' || !ir.id.trim() || seenInputIds.has(ir.id)) continue;
      const rawTargets = Array.isArray(ir.targets) ? ir.targets : [];
      const seenTargets = new Set<string>();
      const targets: CustomFormTargetField[] = [];
      for (const tg of rawTargets) {
        if (!tg || typeof tg !== 'object') continue;
        const sheetId = typeof tg.sheetId === 'string' ? tg.sheetId : '';
        const tableId = typeof tg.tableId === 'string' ? tg.tableId : '';
        const col = typeof tg.col === 'number' && Number.isFinite(tg.col) && tg.col >= 0 ? Math.floor(tg.col) : -1;
        const fieldName = typeof tg.fieldName === 'string' ? tg.fieldName.trim() : '';
        if (!sheetId || !tableId || col < 0 || !validSheetIds.has(sheetId)) continue;
        const tk = `${sheetId}::${tableId}::${col}`;
        if (seenTargets.has(tk)) continue;
        seenTargets.add(tk);
        targets.push({ sheetId, tableId, col, fieldName });
      }
      if (targets.length === 0) continue;
      seenInputIds.add(ir.id);
      const label =
        typeof ir.label === 'string' && ir.label.trim()
          ? ir.label.trim()
          : targets[0].fieldName || 'Field';
      inputs.push({
        id: ir.id,
        label,
        targets,
        ...(typeof ir.dropdownId === 'string' && ir.dropdownId.trim()
          ? { dropdownId: ir.dropdownId.trim() }
          : {}),
        ...(ir.required ? { required: true } : {}),
        ...(typeof ir.placeholder === 'string' && ir.placeholder.trim()
          ? { placeholder: ir.placeholder.trim() }
          : {}),
      });
    }

    seenIds.add(rec.id);
    const nowIso = new Date().toISOString();
    out.push({
      id: rec.id,
      name: rec.name.trim(),
      ...(typeof rec.description === 'string' && rec.description.trim()
        ? { description: rec.description.trim() }
        : {}),
      tables,
      inputs,
      createdAt: typeof rec.createdAt === 'string' ? rec.createdAt : nowIso,
      updatedAt: typeof rec.updatedAt === 'string' ? rec.updatedAt : nowIso,
    });
  }

  return out;
}
