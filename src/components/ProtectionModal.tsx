import {
  BookLock,
  Check,
  Eye,
  EyeOff,
  Grid3X3,
  KeyRound,
  Lock,
  LockOpen,
  Pencil,
  Plus,
  Shield,
  ShieldCheck,
  Trash2,
  X,
} from 'lucide-react';
import React, { useEffect, useMemo, useState } from 'react';
import {
  createProtectionId,
  formatA1Range,
  formatProtectionTargetLabel,
  hashProtectionPassword,
  parseA1RangeRef,
  verifyProtectionPassword,
} from '../spreadsheet/protectionUtils';
import type {
  NormalizedRange,
  ProtectionRule,
  ProtectionScope,
  SheetData,
} from '../spreadsheet/types';

export interface ProtectionModalInitialRequest {
  mode: 'list' | 'create';
  scope?: ProtectionScope;
  sheetId?: string;
  range?: NormalizedRange;
}

interface ProtectionModalProps {
  open: boolean;
  sheets: SheetData[];
  activeSheetId: string;
  activeSelection: NormalizedRange;
  protections: ProtectionRule[];
  initialRequest: ProtectionModalInitialRequest | null;
  onSaveProtections: (next: ProtectionRule[]) => void;
  onToast: (message: string) => void;
  onClose: () => void;
}

type PendingPasswordAction =
  | { kind: 'unlock'; rule: ProtectionRule }
  | { kind: 'edit'; rule: ProtectionRule }
  | { kind: 'delete'; rule: ProtectionRule };

const SCOPE_META: Record<
  ProtectionScope,
  { label: string; desc: string; icon: React.ComponentType<{ className?: string }> }
> = {
  range: {
    label: 'Range',
    desc: 'Lock a cell range on a sheet',
    icon: Grid3X3,
  },
  sheet: {
    label: 'Sheet',
    desc: 'Lock all cells and structure on a sheet',
    icon: Lock,
  },
  workbook: {
    label: 'Workbook',
    desc: 'Lock every sheet and tab in this workbook',
    icon: BookLock,
  },
};

export const ProtectionModal: React.FC<ProtectionModalProps> = ({
  open,
  sheets,
  activeSheetId,
  activeSelection,
  protections,
  initialRequest,
  onSaveProtections,
  onToast,
  onClose,
}) => {
  const [view, setView] = useState<'list' | 'form'>('list');
  const [editingRuleId, setEditingRuleId] = useState<string | null>(null);
  const [scope, setScope] = useState<ProtectionScope>('range');
  const [sheetId, setSheetId] = useState<string>(activeSheetId);
  const [rangeText, setRangeText] = useState<string>(() => formatA1Range(activeSelection));
  const [label, setLabel] = useState('');
  const [note, setNote] = useState('');
  const [usePassword, setUsePassword] = useState(false);
  const [passwordDraft, setPasswordDraft] = useState('');
  const [confirmPassword, setConfirmPassword] = useState('');
  const [showPassword, setShowPassword] = useState(false);
  const [keepExistingPassword, setKeepExistingPassword] = useState(false);
  const [formError, setFormError] = useState<string | null>(null);
  const [saving, setSaving] = useState(false);

  const [pendingAuth, setPendingAuth] = useState<PendingPasswordAction | null>(null);
  const [authPassword, setAuthPassword] = useState('');
  const [authError, setAuthError] = useState<string | null>(null);
  const [authBusy, setAuthBusy] = useState(false);
  const [confirmDeleteId, setConfirmDeleteId] = useState<string | null>(null);

  const editingRule = useMemo(
    () => (editingRuleId ? protections.find((r) => r.id === editingRuleId) ?? null : null),
    [editingRuleId, protections],
  );

  const openCreateForm = (
    nextScope: ProtectionScope = 'range',
    nextSheetId = activeSheetId,
    nextRange = activeSelection,
  ) => {
    setEditingRuleId(null);
    setScope(nextScope);
    setSheetId(sheets.some((s) => s.id === nextSheetId) ? nextSheetId : sheets[0]?.id ?? activeSheetId);
    setRangeText(formatA1Range(nextRange));
    setLabel('');
    setNote('');
    setUsePassword(false);
    setPasswordDraft('');
    setConfirmPassword('');
    setKeepExistingPassword(false);
    setShowPassword(false);
    setFormError(null);
    setPendingAuth(null);
    setConfirmDeleteId(null);
    setView('form');
  };

  const openEditForm = (rule: ProtectionRule) => {
    setEditingRuleId(rule.id);
    setScope(rule.scope);
    setSheetId(rule.sheetId ?? activeSheetId);
    setRangeText(rule.range ? formatA1Range(rule.range) : formatA1Range(activeSelection));
    setLabel(rule.label ?? '');
    setNote(rule.note ?? '');
    setUsePassword(Boolean(rule.password));
    setKeepExistingPassword(Boolean(rule.password));
    setPasswordDraft('');
    setConfirmPassword('');
    setShowPassword(false);
    setFormError(null);
    setPendingAuth(null);
    setConfirmDeleteId(null);
    setView('form');
  };

  useEffect(() => {
    if (!open) return;
    setPendingAuth(null);
    setAuthPassword('');
    setAuthError(null);
    setConfirmDeleteId(null);
    setFormError(null);
    if (initialRequest?.mode === 'create') {
      openCreateForm(
        initialRequest.scope ?? 'range',
        initialRequest.sheetId ?? activeSheetId,
        initialRequest.range ?? activeSelection,
      );
    } else {
      setView('list');
      setEditingRuleId(null);
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [open, initialRequest]);

  useEffect(() => {
    if (!open) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        if (pendingAuth) {
          setPendingAuth(null);
          setAuthPassword('');
          setAuthError(null);
          return;
        }
        onClose();
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [open, pendingAuth, onClose]);

  if (!open) return null;

  const sortedRules = [...protections].sort((a, b) => {
    const order: Record<ProtectionScope, number> = { workbook: 0, sheet: 1, range: 2 };
    if (order[a.scope] !== order[b.scope]) return order[a.scope] - order[b.scope];
    if (a.enabled !== b.enabled) return a.enabled ? -1 : 1;
    return formatProtectionTargetLabel(a, sheets).localeCompare(
      formatProtectionTargetLabel(b, sheets),
    );
  });

  const existingWorkbookRule = protections.find((r) => r.scope === 'workbook');

  const requestUnlock = (rule: ProtectionRule) => {
    if (rule.enabled && rule.password) {
      setPendingAuth({ kind: 'unlock', rule });
      setAuthPassword('');
      setAuthError(null);
      return;
    }
    const nextEnabled = !rule.enabled;
    const next = protections.map((r) =>
      r.id === rule.id
        ? { ...r, enabled: nextEnabled, updatedAt: new Date().toISOString() }
        : r,
    );
    onSaveProtections(next);
    onToast(
      nextEnabled
        ? `Locked ${formatProtectionTargetLabel(rule, sheets)}`
        : `Unlocked ${formatProtectionTargetLabel(rule, sheets)}`,
    );
  };

  const requestEdit = (rule: ProtectionRule) => {
    if (rule.enabled && rule.password) {
      setPendingAuth({ kind: 'edit', rule });
      setAuthPassword('');
      setAuthError(null);
      return;
    }
    openEditForm(rule);
  };

  const requestDelete = (rule: ProtectionRule) => {
    if (rule.enabled && rule.password) {
      setPendingAuth({ kind: 'delete', rule });
      setAuthPassword('');
      setAuthError(null);
      return;
    }
    if (confirmDeleteId !== rule.id) {
      setConfirmDeleteId(rule.id);
      return;
    }
    setConfirmDeleteId(null);
    onSaveProtections(protections.filter((r) => r.id !== rule.id));
    onToast(`Removed protection for ${formatProtectionTargetLabel(rule, sheets)}`);
  };

  const handleConfirmPassword = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!pendingAuth) return;
    setAuthBusy(true);
    setAuthError(null);
    try {
      const ok = await verifyProtectionPassword(authPassword, pendingAuth.rule.password);
      if (!ok) {
        setAuthError('Incorrect password. Please try again.');
        return;
      }
      const action = pendingAuth;
      setPendingAuth(null);
      setAuthPassword('');
      if (action.kind === 'unlock') {
        onSaveProtections(
          protections.map((r) =>
            r.id === action.rule.id
              ? { ...r, enabled: false, updatedAt: new Date().toISOString() }
              : r,
          ),
        );
        onToast(`Unlocked ${formatProtectionTargetLabel(action.rule, sheets)}`);
      } else if (action.kind === 'edit') {
        openEditForm(action.rule);
      } else if (action.kind === 'delete') {
        onSaveProtections(protections.filter((r) => r.id !== action.rule.id));
        onToast(`Removed protection for ${formatProtectionTargetLabel(action.rule, sheets)}`);
      }
    } finally {
      setAuthBusy(false);
    }
  };

  const handleSaveForm = async (e: React.FormEvent) => {
    e.preventDefault();
    setFormError(null);

    if (scope === 'workbook' && !editingRule && existingWorkbookRule) {
      setFormError('This workbook already has a workbook protection rule. Edit it instead.');
      return;
    }

    let targetRange: NormalizedRange | undefined;
    if (scope === 'range') {
      const parsed = parseA1RangeRef(rangeText.trim());
      if (!parsed) {
        setFormError('Enter a valid cell or range reference (for example, A1:D10 or B2).');
        return;
      }
      targetRange = parsed;
    }

    if (usePassword && !keepExistingPassword) {
      if (passwordDraft.length === 0) {
        setFormError('Enter a password or uncheck password protection.');
        return;
      }
      if (passwordDraft !== confirmPassword) {
        setFormError('Passwords do not match.');
        return;
      }
    }

    setSaving(true);
    try {
      const passwordObj = usePassword
        ? keepExistingPassword && editingRule?.password
          ? editingRule.password
          : await hashProtectionPassword(passwordDraft)
        : undefined;
      const now = new Date().toISOString();
      const targetSheetId = scope === 'workbook' ? undefined : sheetId;

      if (editingRule) {
        const updatedRule: ProtectionRule = {
          ...editingRule,
          scope,
          ...(targetSheetId ? { sheetId: targetSheetId } : { sheetId: undefined }),
          ...(targetRange ? { range: targetRange } : { range: undefined }),
          ...(label.trim() ? { label: label.trim() } : { label: undefined }),
          ...(note.trim() ? { note: note.trim() } : { note: undefined }),
          ...(passwordObj ? { password: passwordObj } : { password: undefined }),
          enabled: true,
          updatedAt: now,
        };
        if (updatedRule.sheetId === undefined) delete updatedRule.sheetId;
        if (updatedRule.range === undefined) delete updatedRule.range;
        if (updatedRule.label === undefined) delete updatedRule.label;
        if (updatedRule.note === undefined) delete updatedRule.note;
        if (updatedRule.password === undefined) delete updatedRule.password;

        onSaveProtections(
          protections.map((r) => (r.id === editingRule.id ? updatedRule : r)),
        );
        onToast(`Updated protection for ${formatProtectionTargetLabel(updatedRule, sheets)}`);
      } else {
        const created: ProtectionRule = {
          id: createProtectionId(),
          scope,
          ...(label.trim() ? { label: label.trim() } : {}),
          ...(targetSheetId ? { sheetId: targetSheetId } : {}),
          ...(targetRange ? { range: targetRange } : {}),
          ...(note.trim() ? { note: note.trim() } : {}),
          enabled: true,
          ...(passwordObj ? { password: passwordObj } : {}),
          createdAt: now,
          updatedAt: now,
        };
        onSaveProtections([...protections, created]);
        onToast(`Protected ${formatProtectionTargetLabel(created, sheets)}`);
      }
      setView('list');
      setEditingRuleId(null);
    } finally {
      setSaving(false);
    }
  };

  const activeCount = protections.filter((r) => r.enabled).length;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 p-3 sm:p-4 backdrop-blur-[2px]"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div
        role="dialog"
        aria-modal="true"
        aria-label="Protect sheets, ranges, and workbook"
        className="relative flex w-full max-w-lg max-h-[88vh] flex-col overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-2xl"
        onMouseDown={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="flex items-center justify-between border-b border-slate-200 px-5 py-3.5">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#0D6E52]">
              <Shield className="h-4 w-4" />
            </div>
            <div className="min-w-0">
              <h2 className="text-sm font-semibold text-slate-900 truncate">
                {view === 'form'
                  ? editingRule
                    ? 'Edit protection'
                    : 'Protect content'
                  : 'Sheet & range protection'}
              </h2>
              <p className="text-[11px] text-slate-500 truncate">
                {view === 'form'
                  ? 'Prevent accidental or unauthorized edits with or without a password.'
                  : activeCount === 0
                    ? 'No active locks in this workbook'
                    : `${activeCount} active ${activeCount === 1 ? 'lock' : 'locks'} in this workbook`}
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close protection manager"
            className="inline-flex h-8 w-8 shrink-0 items-center justify-center rounded-lg text-slate-400 hover:bg-slate-100 hover:text-slate-700 cursor-pointer"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Inline password prompt overlay when unlocking/editing/deleting a password-protected rule */}
        {pendingAuth && (
          <div className="border-b border-amber-200 bg-amber-50/90 px-5 py-3">
            <form onSubmit={handleConfirmPassword} className="space-y-2.5">
              <div className="flex items-center gap-2 text-xs font-medium text-amber-900">
                <KeyRound className="h-3.5 w-3.5 shrink-0 text-amber-700" />
                <span>
                  Enter password to{' '}
                  {pendingAuth.kind === 'unlock'
                    ? 'unlock'
                    : pendingAuth.kind === 'edit'
                      ? 'edit'
                      : 'remove'}{' '}
                  <strong className="font-semibold">
                    {pendingAuth.rule.label || formatProtectionTargetLabel(pendingAuth.rule, sheets)}
                  </strong>
                </span>
              </div>
              <div className="flex items-center gap-2">
                <input
                  type="password"
                  autoFocus
                  value={authPassword}
                  onChange={(e) => {
                    setAuthPassword(e.target.value);
                    setAuthError(null);
                  }}
                  placeholder="Password"
                  className="min-w-0 flex-1 rounded-lg border border-amber-300 bg-white px-2.5 py-1.5 text-sm sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
                />
                <button
                  type="submit"
                  disabled={authBusy}
                  className="rounded-lg bg-[#0D6E52] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[#0A5842] disabled:opacity-50 cursor-pointer"
                >
                  Confirm
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setPendingAuth(null);
                    setAuthPassword('');
                    setAuthError(null);
                  }}
                  className="rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                >
                  Cancel
                </button>
              </div>
              {authError && <p className="text-[11px] font-medium text-red-600">{authError}</p>}
            </form>
          </div>
        )}

        {/* Body */}
        {view === 'list' ? (
          <div className="flex-1 overflow-y-auto px-5 py-4 space-y-3">
            {sortedRules.length === 0 ? (
              <div className="rounded-xl border border-dashed border-slate-200 bg-slate-50/70 px-4 py-8 text-center">
                <div className="mx-auto mb-2.5 flex h-10 w-10 items-center justify-center rounded-full bg-white text-slate-400 border border-slate-200">
                  <ShieldCheck className="h-5 w-5" />
                </div>
                <p className="text-sm font-medium text-slate-800">No protections yet</p>
                <p className="mt-1 text-xs text-slate-500 max-w-xs mx-auto">
                  Lock a range of formula cells, protect an entire sheet tab, or lock the whole workbook.
                </p>
                <div className="mt-4 flex flex-wrap items-center justify-center gap-2">
                  <button
                    type="button"
                    onClick={() => openCreateForm('range', activeSheetId, activeSelection)}
                    className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] cursor-pointer"
                  >
                    <Grid3X3 className="h-3.5 w-3.5" />
                    Protect range
                  </button>
                  <button
                    type="button"
                    onClick={() => openCreateForm('sheet', activeSheetId, activeSelection)}
                    className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] cursor-pointer"
                  >
                    <Lock className="h-3.5 w-3.5" />
                    Protect sheet
                  </button>
                  <button
                    type="button"
                    onClick={() => openCreateForm('workbook', activeSheetId, activeSelection)}
                    className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] cursor-pointer"
                  >
                    <BookLock className="h-3.5 w-3.5" />
                    Protect workbook
                  </button>
                </div>
              </div>
            ) : (
              sortedRules.map((rule) => {
                const Meta = SCOPE_META[rule.scope];
                const Icon = Meta.icon;
                const targetLabel = formatProtectionTargetLabel(rule, sheets);
                const confirmingDelete = confirmDeleteId === rule.id;

                return (
                  <div
                    key={rule.id}
                    className={`rounded-xl border px-3.5 py-3 transition-colors ${
                      rule.enabled
                        ? 'border-slate-200 bg-white'
                        : 'border-dashed border-slate-200 bg-slate-50/70'
                    }`}
                  >
                    <div className="flex items-start gap-2.5">
                      <div
                        className={`mt-0.5 flex h-7 w-7 shrink-0 items-center justify-center rounded-lg ${
                          rule.enabled
                            ? 'bg-[#ECFDF5] text-[#0D6E52]'
                            : 'bg-slate-200/70 text-slate-500'
                        }`}
                      >
                        <Icon className="h-3.5 w-3.5" />
                      </div>
                      <div className="min-w-0 flex-1">
                        <div className="flex flex-wrap items-center gap-1.5">
                          <span className="text-xs font-semibold text-slate-900 truncate">
                            {rule.label || targetLabel}
                          </span>
                          <span className="rounded bg-slate-100 px-1.5 py-0.5 text-[10px] font-medium text-slate-600">
                            {Meta.label}
                          </span>
                          {!rule.enabled && (
                            <span className="rounded bg-amber-100 px-1.5 py-0.5 text-[10px] font-medium text-amber-800">
                              Unlocked
                            </span>
                          )}
                          {rule.password && (
                            <span
                              title="Password required to unlock, edit, or remove"
                              className="inline-flex items-center gap-0.5 rounded bg-slate-100 px-1.5 py-0.5 text-[10px] font-medium text-slate-600"
                            >
                              <KeyRound className="h-2.5 w-2.5" />
                              Password
                            </span>
                          )}
                        </div>
                        {rule.label && (
                          <p className="mt-0.5 font-mono text-[11px] text-slate-500 truncate">
                            {targetLabel}
                          </p>
                        )}
                        {rule.note && (
                          <p className="mt-1 text-[11px] text-slate-500 line-clamp-2">{rule.note}</p>
                        )}
                      </div>
                      <div className="flex shrink-0 items-center gap-1">
                        <button
                          type="button"
                          onClick={() => requestUnlock(rule)}
                          title={rule.enabled ? 'Unlock' : 'Re-lock'}
                          aria-label={rule.enabled ? 'Unlock protection' : 'Re-lock protection'}
                          className={`inline-flex h-7 items-center gap-1 rounded-md border px-2 text-[11px] font-medium transition-colors cursor-pointer ${
                            rule.enabled
                              ? 'border-slate-200 bg-white text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52]'
                              : 'border-[#0D6E52]/40 bg-[#ECFDF5] text-[#065F46] hover:bg-[#D1FAE5]'
                          }`}
                        >
                          {rule.enabled ? (
                            <>
                              <LockOpen className="h-3 w-3" />
                              <span className="hidden sm:inline">Unlock</span>
                            </>
                          ) : (
                            <>
                              <Lock className="h-3 w-3" />
                              <span className="hidden sm:inline">Lock</span>
                            </>
                          )}
                        </button>
                        <button
                          type="button"
                          onClick={() => requestEdit(rule)}
                          title="Edit protection"
                          aria-label="Edit protection"
                          className="inline-flex h-7 w-7 items-center justify-center rounded-md border border-slate-200 bg-white text-slate-500 hover:border-slate-300 hover:text-slate-900 cursor-pointer"
                        >
                          <Pencil className="h-3.5 w-3.5" />
                        </button>
                        <button
                          type="button"
                          onClick={() => requestDelete(rule)}
                          title={confirmingDelete ? 'Click again to remove' : 'Remove protection'}
                          aria-label={confirmingDelete ? 'Confirm remove protection' : 'Remove protection'}
                          className={`inline-flex h-7 items-center justify-center rounded-md border transition-colors cursor-pointer ${
                            confirmingDelete
                              ? 'border-red-300 bg-red-600 px-2 text-[11px] font-semibold text-white'
                              : 'w-7 border-slate-200 bg-white text-slate-500 hover:border-red-200 hover:bg-red-50 hover:text-red-600'
                          }`}
                        >
                          {confirmingDelete ? 'Remove?' : <Trash2 className="h-3.5 w-3.5" />}
                        </button>
                      </div>
                    </div>
                  </div>
                );
              })
            )}
          </div>
        ) : (
          <form onSubmit={handleSaveForm} className="flex-1 overflow-y-auto px-5 py-4 space-y-4">
            {/* Scope Picker */}
            <div>
              <label className="mb-1.5 block text-xs font-semibold text-slate-700">
                What to protect
              </label>
              <div className="grid grid-cols-3 gap-2">
                {(['range', 'sheet', 'workbook'] as ProtectionScope[]).map((s) => {
                  const Meta = SCOPE_META[s];
                  const Icon = Meta.icon;
                  const active = scope === s;
                  const disabled = s === 'workbook' && !editingRule && Boolean(existingWorkbookRule);
                  return (
                    <button
                      key={s}
                      type="button"
                      disabled={disabled}
                      onClick={() => {
                        setScope(s);
                        setFormError(null);
                      }}
                      className={`flex flex-col items-center gap-1 rounded-xl border px-2.5 py-2.5 text-center transition-colors cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed ${
                        active
                          ? 'border-[#0D6E52] bg-[#ECFDF5] text-[#065F46]'
                          : 'border-slate-200 bg-white text-slate-600 hover:border-slate-300 hover:bg-slate-50'
                      }`}
                    >
                      <Icon className="h-4 w-4" />
                      <span className="text-xs font-semibold">{Meta.label}</span>
                    </button>
                  );
                })}
              </div>
              <p className="mt-1.5 text-[11px] text-slate-500">{SCOPE_META[scope].desc}</p>
            </div>

            {/* Sheet picker */}
            {scope !== 'workbook' && (
              <div>
                <label className="mb-1 block text-xs font-semibold text-slate-700">Sheet</label>
                <select
                  value={sheetId}
                  onChange={(e) => setSheetId(e.target.value)}
                  className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
                >
                  {sheets.map((s) => (
                    <option key={s.id} value={s.id}>
                      {s.name}
                    </option>
                  ))}
                </select>
              </div>
            )}

            {/* Range input */}
            {scope === 'range' && (
              <div>
                <label className="mb-1 block text-xs font-semibold text-slate-700">
                  Cell range
                </label>
                <input
                  type="text"
                  value={rangeText}
                  onChange={(e) => {
                    setRangeText(e.target.value.toUpperCase());
                    setFormError(null);
                  }}
                  placeholder="A1:D10"
                  className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 font-mono text-sm sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
                />
              </div>
            )}

            {/* Optional Label & Note */}
            <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
              <div>
                <label className="mb-1 block text-xs font-semibold text-slate-700">
                  Label <span className="font-normal text-slate-400">(optional)</span>
                </label>
                <input
                  type="text"
                  value={label}
                  onChange={(e) => setLabel(e.target.value)}
                  placeholder={
                    scope === 'workbook'
                      ? 'Final report'
                      : scope === 'sheet'
                        ? 'Locked summary'
                        : 'Formula cells'
                  }
                  className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
                />
              </div>
              <div>
                <label className="mb-1 block text-xs font-semibold text-slate-700">
                  Warning note <span className="font-normal text-slate-400">(optional)</span>
                </label>
                <input
                  type="text"
                  value={note}
                  onChange={(e) => setNote(e.target.value)}
                  placeholder="e.g. Do not overwrite formulas"
                  className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
                />
              </div>
            </div>

            {/* Optional Password */}
            <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-3 space-y-2.5">
              <label className="flex items-start gap-2.5 cursor-pointer">
                <input
                  type="checkbox"
                  checked={usePassword}
                  onChange={(e) => {
                    const checked = e.target.checked;
                    setUsePassword(checked);
                    if (!checked) {
                      setKeepExistingPassword(false);
                      setPasswordDraft('');
                      setConfirmPassword('');
                    } else if (editingRule?.password) {
                      setKeepExistingPassword(true);
                    }
                    setFormError(null);
                  }}
                  className="mt-0.5 h-4 w-4 rounded border-slate-300 text-[#0D6E52] focus:ring-[#0D6E52]"
                />
                <span className="min-w-0">
                  <span className="block text-xs font-semibold text-slate-800">
                    Require a password to unlock or remove
                  </span>
                  <span className="block text-[11px] text-slate-500">
                    Stored as a salted SHA-256 hash inside your workbook. Leave unchecked for a simple edit lock.
                  </span>
                </span>
              </label>

              {usePassword && keepExistingPassword && editingRule?.password && (
                <div className="flex items-center justify-between gap-2 rounded-lg border border-slate-200 bg-white px-3 py-2">
                  <span className="inline-flex items-center gap-1.5 text-[11px] font-medium text-slate-600">
                    <Check className="h-3.5 w-3.5 text-[#0D6E52]" />
                    Keeping current password
                  </span>
                  <button
                    type="button"
                    onClick={() => {
                      setKeepExistingPassword(false);
                      setPasswordDraft('');
                      setConfirmPassword('');
                    }}
                    className="text-[11px] font-semibold text-[#0D6E52] hover:underline cursor-pointer"
                  >
                    Change password
                  </button>
                </div>
              )}

              {usePassword && !keepExistingPassword && (
                <div className="grid grid-cols-1 gap-2 sm:grid-cols-2">
                  <div className="relative">
                    <input
                      type={showPassword ? 'text' : 'password'}
                      value={passwordDraft}
                      onChange={(e) => {
                        setPasswordDraft(e.target.value);
                        setFormError(null);
                      }}
                      placeholder="New password"
                      className="w-full rounded-lg border border-slate-200 bg-white pl-3 pr-8 py-2 text-sm sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
                    />
                    <button
                      type="button"
                      onClick={() => setShowPassword((v) => !v)}
                      aria-label={showPassword ? 'Hide password' : 'Show password'}
                      className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700 cursor-pointer"
                    >
                      {showPassword ? (
                        <EyeOff className="h-3.5 w-3.5" />
                      ) : (
                        <Eye className="h-3.5 w-3.5" />
                      )}
                    </button>
                  </div>
                  <input
                    type={showPassword ? 'text' : 'password'}
                    value={confirmPassword}
                    onChange={(e) => {
                      setConfirmPassword(e.target.value);
                      setFormError(null);
                    }}
                    placeholder="Confirm password"
                    className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
                  />
                </div>
              )}
            </div>

            {formError && (
              <div className="rounded-lg border border-red-200 bg-red-50 px-3 py-2 text-xs font-medium text-red-700">
                {formError}
              </div>
            )}

            <div className="flex items-center justify-end gap-2 pt-1">
              <button
                type="button"
                onClick={() => {
                  setView('list');
                  setEditingRuleId(null);
                  setFormError(null);
                }}
                className="rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
              >
                Back
              </button>
              <button
                type="submit"
                disabled={saving}
                className="inline-flex items-center gap-1.5 rounded-lg bg-[#0D6E52] px-4 py-2 text-xs font-semibold text-white hover:bg-[#0A5842] disabled:opacity-50 cursor-pointer"
              >
                <Lock className="h-3.5 w-3.5" />
                {editingRule ? 'Save protection' : 'Apply lock'}
              </button>
            </div>
          </form>
        )}

        {/* List Footer */}
        {view === 'list' && (
          <div className="flex items-center justify-between gap-2 border-t border-slate-200 bg-slate-50/70 px-5 py-3">
            <button
              type="button"
              onClick={() => openCreateForm('range', activeSheetId, activeSelection)}
              className="inline-flex items-center gap-1.5 rounded-lg bg-[#0D6E52] px-3.5 py-2 text-xs font-semibold text-white hover:bg-[#0A5842] cursor-pointer"
            >
              <Plus className="h-3.5 w-3.5" />
              New protection
            </button>
            <button
              type="button"
              onClick={onClose}
              className="rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-100 cursor-pointer"
            >
              Done
            </button>
          </div>
        )}
      </div>
    </div>
  );
};

interface UnlockProtectionModalProps {
  rule: ProtectionRule | null;
  actionLabel: string;
  sheets: SheetData[];
  onUnlocked: (ruleId: string) => void;
  onOpenManager: () => void;
  onClose: () => void;
}

export const UnlockProtectionModal: React.FC<UnlockProtectionModalProps> = ({
  rule,
  actionLabel,
  sheets,
  onUnlocked,
  onOpenManager,
  onClose,
}) => {
  const [password, setPassword] = useState('');
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);

  useEffect(() => {
    if (!rule) return;
    setPassword('');
    setError(null);
    setBusy(false);
  }, [rule]);

  useEffect(() => {
    if (!rule) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [rule, onClose]);

  if (!rule) return null;

  const targetLabel = formatProtectionTargetLabel(rule, sheets);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!rule.password) {
      onUnlocked(rule.id);
      return;
    }
    setBusy(true);
    setError(null);
    try {
      const ok = await verifyProtectionPassword(password, rule.password);
      if (!ok) {
        setError('Incorrect password. Please try again.');
        return;
      }
      onUnlocked(rule.id);
    } finally {
      setBusy(false);
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 p-4 backdrop-blur-[2px]"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <form
        onSubmit={handleSubmit}
        role="dialog"
        aria-modal="true"
        aria-label="Protected content"
        className="w-full max-w-sm rounded-2xl border border-slate-200 bg-white p-5 shadow-2xl space-y-4"
        onMouseDown={(e) => e.stopPropagation()}
      >
        <div className="flex items-start gap-3">
          <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-xl bg-amber-100 text-amber-700">
            <Lock className="h-4 w-4" />
          </div>
          <div className="min-w-0 flex-1">
            <h3 className="text-sm font-semibold text-slate-900">
              {rule.scope === 'workbook'
                ? 'Workbook is protected'
                : rule.scope === 'sheet'
                  ? 'Sheet is protected'
                  : 'Range is protected'}
            </h3>
            <p className="mt-0.5 text-xs text-slate-600">
              Cannot {actionLabel} <strong className="font-semibold">{rule.label || targetLabel}</strong>
              {rule.label ? <span className="font-mono text-[11px] text-slate-500"> ({targetLabel})</span> : ''}.
            </p>
            {rule.note && (
              <p className="mt-1.5 rounded-lg bg-slate-50 px-2.5 py-1.5 text-[11px] text-slate-600 border border-slate-200">
                {rule.note}
              </p>
            )}
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close"
            className="text-slate-400 hover:text-slate-700 cursor-pointer"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {rule.password ? (
          <div className="space-y-1.5">
            <label className="block text-xs font-medium text-slate-700">
              Enter password to unlock
            </label>
            <input
              type="password"
              autoFocus
              value={password}
              onChange={(e) => {
                setPassword(e.target.value);
                setError(null);
              }}
              placeholder="Password"
              className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
            />
            {error && <p className="text-[11px] font-medium text-red-600">{error}</p>}
          </div>
        ) : (
          <p className="text-xs text-slate-500">
            Unlock this protection rule to make changes. You can re-lock it anytime from the Protect menu.
          </p>
        )}

        <div className="flex items-center justify-between gap-2 pt-1">
          <button
            type="button"
            onClick={onOpenManager}
            className="text-xs font-medium text-slate-600 hover:text-[#0D6E52] cursor-pointer"
          >
            Manage all…
          </button>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onClose}
              className="rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
            >
              Cancel
            </button>
            <button
              type="submit"
              disabled={busy}
              className="inline-flex items-center gap-1.5 rounded-lg bg-[#0D6E52] px-3.5 py-1.5 text-xs font-semibold text-white hover:bg-[#0A5842] disabled:opacity-50 cursor-pointer"
            >
              <LockOpen className="h-3.5 w-3.5" />
              Unlock
            </button>
          </div>
        </div>
      </form>
    </div>
  );
};
