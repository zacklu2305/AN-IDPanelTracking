import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowDown,
  ArrowUp,
  ArrowUpDown,
  RefreshCw,
  X,
} from 'lucide-react';
import { ALLOW_BIN_DELETE_FOREVER, MAX_SELECT } from '../config';
import type { BinItem } from '../types';
import { formatDateDDMMYYYY } from '../utils/dataUtils';

interface RecycleBinTabProps {
  items: BinItem[];
  retentionDays: number;
  loading: boolean;
  refreshing: boolean;
  loadError: string;
  onRefresh: () => void;
  onRestore: (
    binIds: string[]
  ) => Promise<{ ok: boolean; message?: string }>;
  onDeleteForever: (
    binIds: string[]
  ) => Promise<{ ok: boolean; message?: string }>;
}

type BinSortKey =
  | 'Reason'
  | 'Binned At'
  | 'Binned By'
  | 'daysLeft'
  | 'ID'
  | 'Date'
  | 'Color name'
  | 'Buyer'
  | 'Customer'
  | 'CTS'
  | 'Quantity (pcs)'
  | 'Set samples'
  | 'Tracking'
  | 'Categories'
  | 'Color Origin'
  | 'Remark';

const BIN_COLUMNS: Array<{ key: BinSortKey; label: string }> = [
  { key: 'Reason', label: 'Reason' },
  { key: 'Binned At', label: 'Binned At' },
  { key: 'Binned By', label: 'Binned By' },
  { key: 'daysLeft', label: 'Days left' },
  { key: 'ID', label: 'ID' },
  { key: 'Date', label: 'Date' },
  { key: 'Color name', label: 'Color name' },
  { key: 'Buyer', label: 'Buyer' },
  { key: 'Customer', label: 'Customer' },
  { key: 'CTS', label: 'CTS' },
  { key: 'Quantity (pcs)', label: 'Quantity (pcs)' },
  { key: 'Set samples', label: 'Set samples' },
  { key: 'Tracking', label: 'Tracking' },
  { key: 'Categories', label: 'Categories' },
  { key: 'Color Origin', label: 'Color Origin' },
  { key: 'Remark', label: 'Remark' },
];

const MOBILE_BIN_SORT_OPTIONS: Array<{ value: BinSortKey; label: string }> = [
  { value: 'Binned At', label: 'Binned At' },
  { value: 'Reason', label: 'Reason' },
  { value: 'daysLeft', label: 'Days left' },
  { value: 'Color name', label: 'Color name' },
  { value: 'Customer', label: 'Customer' },
  { value: 'Date', label: 'Date' },
];

const PAGE_SIZE = 50;

function formatDateTimeDDMMYYYYHHMM(value: string): string {
  const s = String(value ?? '').trim();
  if (!s) return '';

  // Direct match for YYYY-MM-DD HH:mm(:ss)? without timezone
  const plainMatch = /^(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2})(?::\d{2})?$/.exec(s);
  if (plainMatch) {
    return `${plainMatch[3]}/${plainMatch[2]}/${plainMatch[1]} ${plainMatch[4]}:${plainMatch[5]}`;
  }

  const parsed = new Date(s);
  if (Number.isNaN(parsed.getTime())) {
    return s;
  }

  const dd = String(parsed.getDate()).padStart(2, '0');
  const mm = String(parsed.getMonth() + 1).padStart(2, '0');
  const yyyy = parsed.getFullYear();
  const hh = String(parsed.getHours()).padStart(2, '0');
  const min = String(parsed.getMinutes()).padStart(2, '0');
  return `${dd}/${mm}/${yyyy} ${hh}:${min}`;
}

function getReasonChipClass(reason: string): string {
  const normalized = String(reason ?? '').trim().toLowerCase();
  if (normalized === 'deleted') return 'reason-chip reason-chip-deleted';
  if (normalized === 'edited') return 'reason-chip reason-chip-edited';
  if (normalized === 'replaced') return 'reason-chip reason-chip-replaced';
  return 'reason-chip reason-chip-replaced';
}

export default function RecycleBinTab({
  items,
  retentionDays,
  loading,
  refreshing,
  loadError,
  onRefresh,
  onRestore,
  onDeleteForever,
}: RecycleBinTabProps) {
  const [search, setSearch] = useState('');
  const [reasonFilter, setReasonFilter] = useState('All');
  const [binnedByFilter, setBinnedByFilter] = useState('All');

  const [sortKey, setSortKey] = useState<BinSortKey>('Binned At');
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('desc');
  const [page, setPage] = useState(1);

  const [selectedBinIds, setSelectedBinIds] = useState<string[]>([]);
  const [selectLimitMsg, setSelectLimitMsg] = useState('');
  const [actionError, setActionError] = useState('');
  const [restoring, setRestoring] = useState(false);

  const [restoreConfirmOpen, setRestoreConfirmOpen] = useState(false);
  const [deleteConfirmOpen, setDeleteConfirmOpen] = useState(false);
  const [deletingForever, setDeletingForever] = useState(false);
  const [deleteModalError, setDeleteModalError] = useState('');

  const [isMobile, setIsMobile] = useState<boolean>(() =>
    typeof window !== 'undefined'
      ? window.matchMedia('(max-width: 767px)').matches
      : false
  );
  const [mobileFiltersOpen, setMobileFiltersOpen] = useState(false);

  const headerCheckboxRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    const mq = window.matchMedia('(max-width: 767px)');
    const onChange = (e: MediaQueryListEvent) => setIsMobile(e.matches);
    setIsMobile(mq.matches);
    mq.addEventListener('change', onChange);
    return () => mq.removeEventListener('change', onChange);
  }, []);

  // Remove selected Bin IDs that no longer exist after reload
  useEffect(() => {
    const existing = new Set(items.map((it) => it['Bin ID']));
    setSelectedBinIds((prev) => {
      const next = prev.filter((id) => existing.has(id));
      return next.length === prev.length ? prev : next;
    });
  }, [items]);

  // Distinct emails found in items
  const binnedByOptions = useMemo(() => {
    const set = new Set<string>();
    for (const item of items) {
      const email = String(item['Binned By'] ?? '').trim();
      if (email) set.add(email);
    }
    return Array.from(set).sort((a, b) => a.localeCompare(b));
  }, [items]);

  const filteredItems = useMemo(() => {
    const q = search.trim().toLowerCase();
    return items.filter((item) => {
      if (reasonFilter !== 'All' && String(item.Reason ?? '').trim() !== reasonFilter) {
        return false;
      }
      if (
        binnedByFilter !== 'All' &&
        String(item['Binned By'] ?? '').trim() !== binnedByFilter
      ) {
        return false;
      }
      if (q) {
        const haystack = [
          item['Bin ID'],
          item.Reason,
          item['Binned At'],
          formatDateTimeDDMMYYYYHHMM(item['Binned At']),
          item['Binned By'],
          String(item.daysLeft ?? ''),
          `${item.daysLeft} days`,
          item.ID,
          item.Date,
          formatDateDDMMYYYY(item.Date),
          item['Color name'],
          item.Buyer,
          item.Customer,
          item.CTS,
          String(item['Quantity (pcs)'] ?? ''),
          item['Set samples'],
          item.Tracking,
          item.Categories,
          item['Color Origin'],
          item.Remark,
        ]
          .join(' ')
          .toLowerCase();
        if (!haystack.includes(q)) return false;
      }
      return true;
    });
  }, [items, search, reasonFilter, binnedByFilter]);

  const sortedItems = useMemo(() => {
    const dir = sortDir === 'asc' ? 1 : -1;
    return [...filteredItems].sort((a, b) => {
      if (sortKey === 'Binned At') {
        const ta = Date.parse(a['Binned At'] || '') || 0;
        const tb = Date.parse(b['Binned At'] || '') || 0;
        if (ta !== tb) return (ta - tb) * dir;
        return String(a['Bin ID']).localeCompare(String(b['Bin ID'])) * dir;
      }
      if (sortKey === 'Date') {
        const ta = Date.parse(a.Date || '') || 0;
        const tb = Date.parse(b.Date || '') || 0;
        if (ta !== tb) return (ta - tb) * dir;
        return String(a.ID).localeCompare(String(b.ID)) * dir;
      }
      if (sortKey === 'daysLeft') {
        const na = Number(a.daysLeft ?? 0);
        const nb = Number(b.daysLeft ?? 0);
        if (na !== nb) return (na - nb) * dir;
        return 0;
      }
      if (sortKey === 'Quantity (pcs)') {
        const na = Number(a['Quantity (pcs)'] ?? 0);
        const nb = Number(b['Quantity (pcs)'] ?? 0);
        if (na !== nb) return (na - nb) * dir;
        return 0;
      }
      const sa = String(a[sortKey] ?? '').toLowerCase();
      const sb = String(b[sortKey] ?? '').toLowerCase();
      return sa.localeCompare(sb) * dir;
    });
  }, [filteredItems, sortKey, sortDir]);

  useEffect(() => {
    setPage(1);
  }, [search, reasonFilter, binnedByFilter]);

  const totalPages = Math.max(1, Math.ceil(sortedItems.length / PAGE_SIZE));
  const currentPage = Math.min(page, totalPages);

  const pageRows = useMemo(() => {
    const start = (currentPage - 1) * PAGE_SIZE;
    return sortedItems.slice(start, start + PAGE_SIZE);
  }, [sortedItems, currentPage]);

  const visiblePageNumbers = useMemo(() => {
    const maxButtons = 5;
    let start = Math.max(1, currentPage - Math.floor(maxButtons / 2));
    const end = Math.min(totalPages, start + maxButtons - 1);
    start = Math.max(1, end - maxButtons + 1);
    const nums: number[] = [];
    for (let p = start; p <= end; p += 1) {
      nums.push(p);
    }
    return nums;
  }, [currentPage, totalPages]);

  const selectedSet = useMemo(() => new Set(selectedBinIds), [selectedBinIds]);

  const selectedItems = useMemo(() => {
    const map = new Map(items.map((it) => [it['Bin ID'], it]));
    const result: BinItem[] = [];
    for (const id of selectedBinIds) {
      const found = map.get(id);
      if (found) result.push(found);
    }
    return result;
  }, [items, selectedBinIds]);

  const selectedOnPageCount = useMemo(
    () => pageRows.filter((row) => selectedSet.has(row['Bin ID'])).length,
    [pageRows, selectedSet]
  );

  const allOnPageSelected =
    pageRows.length > 0 && selectedOnPageCount === pageRows.length;
  const someOnPageSelected =
    selectedOnPageCount > 0 && selectedOnPageCount < pageRows.length;

  useEffect(() => {
    if (headerCheckboxRef.current) {
      headerCheckboxRef.current.indeterminate = someOnPageSelected;
    }
  }, [someOnPageSelected]);

  const toggleRow = (binId: string) => {
    setActionError('');
    if (selectedSet.has(binId)) {
      setSelectedBinIds((prev) => prev.filter((id) => id !== binId));
      setSelectLimitMsg('');
      return;
    }
    if (selectedBinIds.length >= MAX_SELECT) {
      setSelectLimitMsg(`You can select up to ${MAX_SELECT} records at a time.`);
      return;
    }
    setSelectLimitMsg('');
    setSelectedBinIds((prev) => [...prev, binId]);
  };

  const togglePageAll = () => {
    setActionError('');
    if (allOnPageSelected) {
      const pageIdSet = new Set(pageRows.map((r) => r['Bin ID']));
      setSelectedBinIds((prev) => prev.filter((id) => !pageIdSet.has(id)));
      setSelectLimitMsg('');
      return;
    }
    const toAdd = pageRows
      .map((r) => r['Bin ID'])
      .filter((id) => !selectedSet.has(id));
    if (selectedBinIds.length + toAdd.length > MAX_SELECT) {
      setSelectLimitMsg(`You can select up to ${MAX_SELECT} records at a time.`);
      return;
    }
    setSelectLimitMsg('');
    setSelectedBinIds((prev) => [...prev, ...toAdd]);
  };

  const handleClearSelection = () => {
    setSelectedBinIds([]);
    setSelectLimitMsg('');
    setActionError('');
  };

  const handleSortClick = (key: BinSortKey) => {
    if (sortKey === key) {
      setSortDir((prev) => (prev === 'asc' ? 'desc' : 'asc'));
    } else {
      setSortKey(key);
      setSortDir(key === 'Binned At' ? 'desc' : 'asc');
    }
  };

  const executeRestore = async () => {
    if (selectedBinIds.length === 0 || restoring) return;
    setRestoring(true);
    setActionError('');
    try {
      const res = await onRestore(selectedBinIds);
      if (res.ok) {
        setRestoreConfirmOpen(false);
        setSelectedBinIds([]);
        setSelectLimitMsg('');
        setActionError('');
      } else {
        setRestoreConfirmOpen(false);
        setActionError(res.message || 'Failed to restore items.');
      }
    } finally {
      setRestoring(false);
    }
  };

  const handleRestoreClick = () => {
    if (selectedItems.length === 0 || restoring) return;
    setActionError('');
    const hasEditedOrReplaced = selectedItems.some(
      (item) => String(item.Reason ?? '').trim() !== 'Deleted'
    );
    if (hasEditedOrReplaced) {
      setRestoreConfirmOpen(true);
    } else {
      void executeRestore();
    }
  };

  const handleDeleteForeverConfirm = async () => {
    if (!ALLOW_BIN_DELETE_FOREVER || selectedBinIds.length === 0 || deletingForever) return;
    setDeletingForever(true);
    setDeleteModalError('');
    try {
      const res = await onDeleteForever(selectedBinIds);
      if (res.ok) {
        setDeleteConfirmOpen(false);
        setSelectedBinIds([]);
        setSelectLimitMsg('');
        setActionError('');
      } else {
        setDeleteModalError(res.message || 'Failed to delete items.');
      }
    } finally {
      setDeletingForever(false);
    }
  };

  const activeFilterCount =
    (reasonFilter !== 'All' ? 1 : 0) + (binnedByFilter !== 'All' ? 1 : 0);

  const selectedCount = selectedBinIds.length;
  const barErrorText = actionError || selectLimitMsg;

  const renderConfirmDialogs = () => (
    <>
      {restoreConfirmOpen && (
        <div
          className="modal-backdrop modal-backdrop-sheet"
          role="dialog"
          aria-modal="true"
          aria-label={`Restore ${selectedCount} items?`}
        >
          <div className="glass-card modal-dialog delete-modal">
            <button
              type="button"
              className="modal-close-btn"
              onClick={() => setRestoreConfirmOpen(false)}
              disabled={restoring}
              aria-label="Close"
            >
              <X size={18} />
            </button>

            <h3 className="m-0 mb-2 text-lg font-bold text-dark">
              Restore {selectedCount} items?
            </h3>

            <p className="m-0 mb-4 text-sm bin-subtitle">
              For records that still exist, the current version will be replaced. The current version is kept in the Recycle Bin as &apos;Replaced&apos;.
            </p>

            <div className="sheet-actions flex items-center justify-end gap-2">
              <button
                type="button"
                className="btn-glass bin-modal-btn"
                onClick={() => setRestoreConfirmOpen(false)}
                disabled={restoring}
              >
                Cancel
              </button>
              <button
                type="button"
                className="btn-bin-restore bin-modal-btn"
                onClick={() => void executeRestore()}
                disabled={restoring}
              >
                {restoring ? 'Restoring...' : 'Restore'}
              </button>
            </div>
          </div>
        </div>
      )}

      {ALLOW_BIN_DELETE_FOREVER && deleteConfirmOpen && (
        <div
          className="modal-backdrop modal-backdrop-sheet"
          role="dialog"
          aria-modal="true"
          aria-label={`Delete ${selectedCount} items forever?`}
        >
          <div className="glass-card modal-dialog delete-modal">
            <button
              type="button"
              className="modal-close-btn"
              onClick={() => {
                setDeleteConfirmOpen(false);
                setDeleteModalError('');
              }}
              disabled={deletingForever}
              aria-label="Close"
            >
              <X size={18} />
            </button>

            <h3 className="m-0 mb-2 text-lg font-bold text-dark">
              Delete {selectedCount} items forever?
            </h3>

            <p className="m-0 mb-4 text-sm bin-subtitle">
              This cannot be undone.
            </p>

            {deleteModalError && (
              <div className="field-error mb-3">{deleteModalError}</div>
            )}

            <div className="sheet-actions flex items-center justify-end gap-2">
              <button
                type="button"
                className="btn-glass bin-modal-btn"
                onClick={() => {
                  setDeleteConfirmOpen(false);
                  setDeleteModalError('');
                }}
                disabled={deletingForever}
              >
                Cancel
              </button>
              <button
                type="button"
                className="btn-bulk-danger bin-modal-btn"
                onClick={() => void handleDeleteForeverConfirm()}
                disabled={deletingForever}
              >
                {deletingForever ? 'Deleting...' : 'Delete forever'}
              </button>
            </div>
          </div>
        </div>
      )}
    </>
  );

  if (isMobile) {
    return (
      <div
        className={
          selectedCount > 0
            ? 'mobile-master-wrap mobile-has-selection-bar'
            : 'mobile-master-wrap'
        }
      >
        <div className="glass-card mobile-master-controls">
          <div className="mobile-master-header">
            <div>
              <h2 className="m-0 text-base font-bold text-dark">Recycle Bin</h2>
              <p className="m-0 mt-1 text-xs bin-subtitle">
                Items stay here for {retentionDays} days, then are removed automatically.
              </p>
            </div>
            <button
              type="button"
              className="btn-glass mobile-refresh-btn"
              onClick={onRefresh}
              disabled={loading || refreshing}
            >
              <RefreshCw
                size={15}
                className={loading || refreshing ? 'animate-spin' : ''}
              />
              <span>Refresh</span>
            </button>
          </div>

          <div className="text-xs font-semibold text-dark">
            Showing {filteredItems.length} of {items.length} items
          </div>

          <div className="filter-field">
            <input
              type="text"
              className="glass-input"
              placeholder="Search recycle bin..."
              aria-label="Search recycle bin"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
            />
          </div>

          <div className="mobile-filter-sort-row">
            <button
              type="button"
              className={
                mobileFiltersOpen || activeFilterCount > 0
                  ? 'btn-primary mobile-filters-toggle'
                  : 'btn-glass mobile-filters-toggle'
              }
              onClick={() => setMobileFiltersOpen((prev) => !prev)}
              aria-expanded={mobileFiltersOpen}
            >
              {activeFilterCount > 0 ? `Filters (${activeFilterCount})` : 'Filters'}
            </button>

            <div className="mobile-sort-group">
              <select
                className="glass-input mobile-sort-select"
                aria-label="Sort by"
                value={sortKey}
                onChange={(e) => setSortKey(e.target.value as BinSortKey)}
              >
                {MOBILE_BIN_SORT_OPTIONS.map((opt) => (
                  <option key={opt.value} value={opt.value}>
                    Sort by: {opt.label}
                  </option>
                ))}
              </select>

              <button
                type="button"
                className="btn-glass mobile-sort-dir-btn"
                aria-label={sortDir === 'asc' ? 'Sort ascending' : 'Sort descending'}
                title={sortDir === 'asc' ? 'Ascending' : 'Descending'}
                onClick={() => setSortDir((prev) => (prev === 'asc' ? 'desc' : 'asc'))}
              >
                {sortDir === 'asc' ? <ArrowUp size={16} /> : <ArrowDown size={16} />}
              </button>
            </div>
          </div>

          {mobileFiltersOpen && (
            <div className="mobile-filters-panel">
              <div className="mobile-filters-two-col">
                <div className="filter-field">
                  <span className="filter-label">Reason</span>
                  <select
                    className="glass-input"
                    value={reasonFilter}
                    onChange={(e) => setReasonFilter(e.target.value)}
                  >
                    <option value="All">All</option>
                    <option value="Deleted">Deleted</option>
                    <option value="Edited">Edited</option>
                    <option value="Replaced">Replaced</option>
                  </select>
                </div>

                <div className="filter-field">
                  <span className="filter-label">Binned by</span>
                  <select
                    className="glass-input"
                    value={binnedByFilter}
                    onChange={(e) => setBinnedByFilter(e.target.value)}
                  >
                    <option value="All">All</option>
                    {binnedByOptions.map((email) => (
                      <option key={email} value={email}>
                        {email}
                      </option>
                    ))}
                  </select>
                </div>
              </div>
            </div>
          )}

          {loadError && <div className="field-error">{loadError}</div>}
        </div>

        <div className="mobile-records-list">
          {loading ? (
            <div className="glass-card mobile-record-card text-center py-8 text-muted">
              Loading...
            </div>
          ) : items.length === 0 ? (
            <div className="glass-card mobile-record-card text-center py-8 text-muted">
              The Recycle Bin is empty.
            </div>
          ) : pageRows.length === 0 ? (
            <div className="glass-card mobile-record-card text-center py-8 text-muted">
              No matching items.
            </div>
          ) : (
            pageRows.map((item) => {
              const binId = item['Bin ID'];
              const isSelected = selectedSet.has(binId);
              const isExpiringSoon = Number(item.daysLeft) <= 7;
              return (
                <div
                  key={binId}
                  className={
                    isSelected
                      ? 'glass-card mobile-record-card row-selected'
                      : 'glass-card mobile-record-card'
                  }
                >
                  <div className="mobile-card-select-header">
                    <label className="mobile-card-checkbox-wrap">
                      <input
                        type="checkbox"
                        className="row-checkbox"
                        checked={isSelected}
                        onChange={() => toggleRow(binId)}
                        aria-label={`Select ${item['Color name']} (${item.ID})`}
                      />
                    </label>

                    <div className="mobile-card-select-body">
                      <div className="mobile-record-top">
                        <span className={getReasonChipClass(item.Reason)}>
                          {item.Reason}
                        </span>
                        <span
                          className={
                            isExpiringSoon
                              ? 'bin-days-urgent font-mono-num text-xs font-semibold'
                              : 'mobile-record-date font-mono-num'
                          }
                        >
                          {item.daysLeft} days left
                        </span>
                      </div>

                      <div className="mobile-record-name mt-1">
                        {item['Color name']}
                      </div>

                      <div className="mobile-record-sub font-mono-num">
                        ID: {item.ID}
                        {item.Customer ? ` · ${item.Customer}` : ''}
                      </div>

                      <div className="mobile-record-meta mt-1">
                        Binned by: {item['Binned By']}
                      </div>
                      <div className="mobile-record-meta font-mono-num">
                        Binned at: {formatDateTimeDDMMYYYYHHMM(item['Binned At'])}
                      </div>
                    </div>
                  </div>
                </div>
              );
            })
          )}
        </div>

        {!loading && items.length > 0 && (
          <div className="mobile-pager">
            <button
              type="button"
              className="btn-glass mobile-pager-btn"
              disabled={currentPage <= 1}
              onClick={() => setPage(1)}
            >
              First
            </button>
            <button
              type="button"
              className="btn-glass mobile-pager-btn"
              disabled={currentPage <= 1}
              onClick={() => setPage((p) => Math.max(1, p - 1))}
            >
              Previous
            </button>
            <div className="mobile-pager-status">
              Page {currentPage} of {totalPages}
            </div>
            <button
              type="button"
              className="btn-glass mobile-pager-btn"
              disabled={currentPage >= totalPages}
              onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
            >
              Next
            </button>
            <button
              type="button"
              className="btn-glass mobile-pager-btn"
              disabled={currentPage >= totalPages}
              onClick={() => setPage(totalPages)}
            >
              Last
            </button>
          </div>
        )}

        {selectedCount > 0 && (
          <div className="mobile-selection-bar">
            {barErrorText && (
              <div className="selection-bar-error">{barErrorText}</div>
            )}
            <div className="mobile-selection-bar-row">
              <button
                type="button"
                className="btn-bin-restore mobile-bar-btn"
                onClick={handleRestoreClick}
                disabled={restoring}
              >
                {restoring ? 'Restoring...' : `Restore (${selectedCount})`}
              </button>
              {ALLOW_BIN_DELETE_FOREVER && (
                <button
                  type="button"
                  className="btn-bulk-delete-outline mobile-bar-btn"
                  onClick={() => {
                    setDeleteModalError('');
                    setDeleteConfirmOpen(true);
                  }}
                  disabled={restoring}
                >
                  Delete forever ({selectedCount})
                </button>
              )}
              <button
                type="button"
                className="selection-clear-link mobile-bar-clear"
                onClick={handleClearSelection}
                disabled={restoring}
              >
                Clear
              </button>
            </div>
          </div>
        )}

        {renderConfirmDialogs()}
      </div>
    );
  }

  return (
    <div className="glass-card">
      <div className="master-toolbar">
        <div>
          <h2 className="m-0 text-lg font-bold text-dark">Recycle Bin</h2>
          <p className="m-0 mt-1 text-sm bin-subtitle">
            Items stay here for {retentionDays} days, then are removed automatically.
          </p>
        </div>

        <button
          type="button"
          className="btn-glass bin-refresh-btn"
          onClick={onRefresh}
          disabled={loading || refreshing}
        >
          <RefreshCw
            size={16}
            className={loading || refreshing ? 'animate-spin' : ''}
          />
          <span>Refresh</span>
        </button>
      </div>

      {/* Filters row */}
      <div className="bin-filters-row">
        <div className="filter-field bin-filter-search">
          <span className="filter-label">Search</span>
          <input
            type="text"
            className="glass-input"
            placeholder="Search recycle bin..."
            value={search}
            onChange={(e) => setSearch(e.target.value)}
          />
        </div>

        <div className="filter-field bin-filter-select">
          <span className="filter-label">Reason</span>
          <select
            className="glass-input"
            value={reasonFilter}
            onChange={(e) => setReasonFilter(e.target.value)}
          >
            <option value="All">All</option>
            <option value="Deleted">Deleted</option>
            <option value="Edited">Edited</option>
            <option value="Replaced">Replaced</option>
          </select>
        </div>

        <div className="filter-field bin-filter-select">
          <span className="filter-label">Binned by</span>
          <select
            className="glass-input"
            value={binnedByFilter}
            onChange={(e) => setBinnedByFilter(e.target.value)}
          >
            <option value="All">All</option>
            {binnedByOptions.map((email) => (
              <option key={email} value={email}>
                {email}
              </option>
            ))}
          </select>
        </div>

        <div className="bin-showing-count text-sm font-semibold text-dark">
          Showing {filteredItems.length} of {items.length} items
        </div>
      </div>

      {loadError && <div className="field-error mb-3">{loadError}</div>}

      {/* Selection bar above table */}
      {selectedCount > 0 && (
        <div className="glass-box selection-bar">
          <div className="selection-bar-main">
            <span className="selection-count font-mono-num">
              {selectedCount} selected
            </span>

            <button
              type="button"
              className="btn-bin-restore"
              onClick={handleRestoreClick}
              disabled={restoring}
            >
              {restoring ? 'Restoring...' : `Restore (${selectedCount})`}
            </button>

            {ALLOW_BIN_DELETE_FOREVER && (
              <button
                type="button"
                className="btn-bulk-delete-outline"
                onClick={() => {
                  setDeleteModalError('');
                  setDeleteConfirmOpen(true);
                }}
                disabled={restoring}
              >
                Delete forever ({selectedCount})
              </button>
            )}

            <button
              type="button"
              className="selection-clear-link"
              onClick={handleClearSelection}
              disabled={restoring}
            >
              Clear selection
            </button>
          </div>

          {barErrorText && (
            <div className="selection-bar-error">{barErrorText}</div>
          )}
        </div>
      )}

      {/* Table / Empty / Loading */}
      {loading ? (
        <div className="glass-box bin-state-box">Loading...</div>
      ) : items.length === 0 ? (
        <div className="glass-box bin-state-box">The Recycle Bin is empty.</div>
      ) : (
        <>
          <div className="master-table-scroll">
            <table className="data-table">
              <thead>
                <tr>
                  <th className="checkbox-col">
                    <input
                      ref={headerCheckboxRef}
                      type="checkbox"
                      className="row-checkbox"
                      checked={allOnPageSelected}
                      onChange={togglePageAll}
                      aria-label="Select all items on this page"
                    />
                  </th>
                  {BIN_COLUMNS.map((col) => {
                    const isSorted = sortKey === col.key;
                    return (
                      <th key={col.key}>
                        <button
                          type="button"
                          className="th-sort-btn"
                          onClick={() => handleSortClick(col.key)}
                        >
                          <span>{col.label}</span>
                          {isSorted ? (
                            sortDir === 'asc' ? (
                              <ArrowUp size={14} />
                            ) : (
                              <ArrowDown size={14} />
                            )
                          ) : (
                            <ArrowUpDown size={13} className="opacity-45" />
                          )}
                        </button>
                      </th>
                    );
                  })}
                </tr>
              </thead>
              <tbody>
                {pageRows.length === 0 ? (
                  <tr>
                    <td colSpan={17} className="text-center py-8">
                      No matching items.
                    </td>
                  </tr>
                ) : (
                  pageRows.map((item) => {
                    const binId = item['Bin ID'];
                    const isSelected = selectedSet.has(binId);
                    const isExpiringSoon = Number(item.daysLeft) <= 7;
                    return (
                      <tr
                        key={binId}
                        className={isSelected ? 'row-selected' : ''}
                      >
                        <td className="checkbox-col">
                          <input
                            type="checkbox"
                            className="row-checkbox"
                            checked={isSelected}
                            onChange={() => toggleRow(binId)}
                            aria-label={`Select ${item['Color name']} (${item.ID})`}
                          />
                        </td>
                        <td className="whitespace-nowrap">
                          <span className={getReasonChipClass(item.Reason)}>
                            {item.Reason}
                          </span>
                        </td>
                        <td className="whitespace-nowrap font-mono-num">
                          {formatDateTimeDDMMYYYYHHMM(item['Binned At'])}
                        </td>
                        <td className="whitespace-nowrap">{item['Binned By']}</td>
                        <td
                          className={
                            isExpiringSoon
                              ? 'whitespace-nowrap font-mono-num bin-days-urgent'
                              : 'whitespace-nowrap font-mono-num'
                          }
                        >
                          {item.daysLeft} days
                        </td>
                        <td className="whitespace-nowrap font-mono-num">
                          {item.ID}
                        </td>
                        <td className="whitespace-nowrap font-mono-num">
                          {formatDateDDMMYYYY(item.Date)}
                        </td>
                        <td>{item['Color name']}</td>
                        <td>{item.Buyer}</td>
                        <td>{item.Customer}</td>
                        <td>{item.CTS}</td>
                        <td className="text-right font-mono-num">
                          {item['Quantity (pcs)']}
                        </td>
                        <td>{item['Set samples']}</td>
                        <td>{item.Tracking}</td>
                        <td>{item.Categories}</td>
                        <td>{item['Color Origin']}</td>
                        <td>{item.Remark}</td>
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          </div>

          <div className="pagination-bar">
            <div className="text-sm font-medium text-dark">
              Page {currentPage} of {totalPages}
            </div>
            <div className="flex items-center gap-1.5 flex-wrap">
              <button
                type="button"
                className="btn-glass"
                disabled={currentPage <= 1}
                onClick={() => setPage(1)}
              >
                First
              </button>
              <button
                type="button"
                className="btn-glass"
                disabled={currentPage <= 1}
                onClick={() => setPage((p) => Math.max(1, p - 1))}
              >
                Prev
              </button>
              {visiblePageNumbers.map((pageNum) => (
                <button
                  key={pageNum}
                  type="button"
                  className={
                    pageNum === currentPage
                      ? 'btn-primary btn-page'
                      : 'btn-glass btn-page'
                  }
                  onClick={() => setPage(pageNum)}
                >
                  {pageNum}
                </button>
              ))}
              <button
                type="button"
                className="btn-glass"
                disabled={currentPage >= totalPages}
                onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
              >
                Next
              </button>
              <button
                type="button"
                className="btn-glass"
                disabled={currentPage >= totalPages}
                onClick={() => setPage(totalPages)}
              >
                Last
              </button>
            </div>
          </div>
        </>
      )}

      {renderConfirmDialogs()}
    </div>
  );
}
