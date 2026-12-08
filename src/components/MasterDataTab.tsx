import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowDown,
  ArrowUp,
  ArrowUpDown,
  Download,
  Pencil,
  RefreshCw,
  Trash2,
  Upload,
} from 'lucide-react';
import {
  ENABLE_BULK_DELETE,
  ENABLE_EXPORT_MASTERDATA,
  ENABLE_UPLOAD,
  MAX_SELECT,
  OPEN_ON_LAST_PAGE,
} from '../config';
import type {
  ColorRecord,
  HelperKey,
  HelperLists,
  RecordPayload,
  UploadRecordPayload,
} from '../types';
import { formatDateDDMMYYYY } from '../utils/dataUtils';
import { exportMasterDataToExcel } from '../utils/exportMasterData';
import BulkDeleteConfirmModal from './BulkDeleteConfirmModal';
import DeleteConfirmModal from './DeleteConfirmModal';
import MultiSelectFilter from './MultiSelectFilter';
import RecordFormModal, { type RecordSaveResult } from './RecordFormModal';
import UploadDataModal from './UploadDataModal';

interface MasterDataTabProps {
  records: ColorRecord[];
  helpers: HelperLists;
  loading: boolean;
  refreshing: boolean;
  isLoggedIn: boolean;
  highlightId: string | null;
  onRefresh: () => void;
  onSaveRecord: (
    mode: 'add' | 'edit',
    payload: RecordPayload,
    id?: string
  ) => Promise<RecordSaveResult>;
  onDeleteRecord: (record: ColorRecord) => Promise<{ ok: boolean; message?: string }>;
  onBulkDelete: (ids: string[]) => Promise<{ ok: boolean; message?: string }>;
  onUploadBatch: (
    fileName: string,
    rows: UploadRecordPayload[]
  ) => Promise<{ ok: boolean; message?: string }>;
}

type SortKey =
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

const COLUMNS: SortKey[] = [
  'Date',
  'Color name',
  'Buyer',
  'Customer',
  'CTS',
  'Quantity (pcs)',
  'Set samples',
  'Tracking',
  'Categories',
  'Color Origin',
  'Remark',
];

const DROPDOWN_KEYS: HelperKey[] = [
  'Buyer',
  'Customer',
  'CTS',
  'Tracking',
  'Categories',
  'Color Origin',
];

const MOBILE_SORT_OPTIONS: Array<{ value: SortKey; label: string }> = [
  { value: 'Date', label: 'Date' },
  { value: 'Color name', label: 'Color name' },
  { value: 'Buyer', label: 'Buyer' },
  { value: 'Customer', label: 'Customer' },
  { value: 'CTS', label: 'CTS' },
  { value: 'Quantity (pcs)', label: 'Quantity' },
  { value: 'Tracking', label: 'Tracking' },
  { value: 'Categories', label: 'Categories' },
];

const PAGE_SIZE = 50;

export default function MasterDataTab({
  records,
  helpers,
  loading,
  refreshing,
  isLoggedIn,
  highlightId,
  onRefresh,
  onSaveRecord,
  onDeleteRecord,
  onBulkDelete,
  onUploadBatch,
}: MasterDataTabProps) {
  const [search, setSearch] = useState('');
  const [dateFrom, setDateFrom] = useState('');
  const [dateTo, setDateTo] = useState('');
  const [dropdownFilters, setDropdownFilters] = useState<Record<HelperKey, string[]>>({
    Buyer: [],
    Customer: [],
    CTS: [],
    Tracking: [],
    Categories: [],
    'Color Origin': [],
  });

  const [sortKey, setSortKey] = useState<SortKey>('Date');
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>(
    OPEN_ON_LAST_PAGE ? 'asc' : 'desc'
  );
  const [page, setPage] = useState(1);

  const [isMobile, setIsMobile] = useState<boolean>(() =>
    typeof window !== 'undefined'
      ? window.matchMedia('(max-width: 767px)').matches
      : false
  );
  const [mobileFiltersOpen, setMobileFiltersOpen] = useState(false);

  useEffect(() => {
    const mq = window.matchMedia('(max-width: 767px)');
    const onChange = (e: MediaQueryListEvent) => setIsMobile(e.matches);
    setIsMobile(mq.matches);
    mq.addEventListener('change', onChange);
    return () => mq.removeEventListener('change', onChange);
  }, []);

  const tableScrollRef = useRef<HTMLDivElement | null>(null);
  const highlightedRowRef = useRef<HTMLTableRowElement | null>(null);
  const highlightedCardRef = useRef<HTMLDivElement | null>(null);
  const didInitLastPageRef = useRef(false);
  const shouldScrollBottomRef = useRef(false);
  const filtersInitializedRef = useRef(false);

  const [formModal, setFormModal] = useState<{
    open: boolean;
    mode: 'add' | 'edit';
    record: ColorRecord | null;
  }>({ open: false, mode: 'add', record: null });

  const [deleteTarget, setDeleteTarget] = useState<ColorRecord | null>(null);

  const showMultiSelect = isLoggedIn && ENABLE_BULK_DELETE;
  const showUpload = isLoggedIn && ENABLE_UPLOAD;
  const [selectedIds, setSelectedIds] = useState<string[]>([]);
  const [selectLimitMsg, setSelectLimitMsg] = useState('');
  const [bulkDeleteOpen, setBulkDeleteOpen] = useState(false);
  const [uploadModalOpen, setUploadModalOpen] = useState(false);
  const [exporting, setExporting] = useState(false);
  const [exportError, setExportError] = useState('');
  const headerCheckboxRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    if (!showMultiSelect) {
      setSelectedIds([]);
      setSelectLimitMsg('');
      setBulkDeleteOpen(false);
    }
  }, [showMultiSelect]);

  useEffect(() => {
    if (!showUpload) {
      setUploadModalOpen(false);
    }
  }, [showUpload]);

  useEffect(() => {
    const existingIds = new Set(records.map((r) => r.ID));
    setSelectedIds((prev) => {
      const next = prev.filter((id) => existingIds.has(id));
      return next.length === prev.length ? prev : next;
    });
  }, [records]);

  const activeFilterCount =
    (dateFrom ? 1 : 0) +
    (dateTo ? 1 : 0) +
    DROPDOWN_KEYS.reduce((acc, key) => acc + (dropdownFilters[key].length > 0 ? 1 : 0), 0);

  // Distinct options per dropdown taken from the data
  const dropdownOptions = useMemo(() => {
    const result = {} as Record<HelperKey, string[]>;
    for (const key of DROPDOWN_KEYS) {
      const set = new Set<string>();
      for (const rec of records) {
        const val = String(rec[key] ?? '').trim();
        if (val) set.add(val);
      }
      result[key] = Array.from(set).sort((a, b) => a.localeCompare(b));
    }
    return result;
  }, [records]);

  // Filter records
  const filteredRecords = useMemo(() => {
    const q = search.trim().toLowerCase();
    return records.filter((rec) => {
      if (dateFrom && String(rec.Date || '') < dateFrom) return false;
      if (dateTo && String(rec.Date || '') > dateTo) return false;

      for (const key of DROPDOWN_KEYS) {
        const selected = dropdownFilters[key];
        if (selected.length > 0) {
          const val = String(rec[key] ?? '').trim();
          if (!selected.includes(val)) return false;
        }
      }

      if (q) {
        const haystack = [
          rec.Date,
          formatDateDDMMYYYY(rec.Date),
          rec['Color name'],
          rec.Buyer,
          rec.Customer,
          rec.CTS,
          String(rec['Quantity (pcs)'] ?? ''),
          rec['Set samples'],
          rec.Tracking,
          rec.Categories,
          rec['Color Origin'],
          rec.Remark,
        ]
          .join(' ')
          .toLowerCase();
        if (!haystack.includes(q)) return false;
      }

      return true;
    });
  }, [records, search, dateFrom, dateTo, dropdownFilters]);

  // Sort filtered records (when OPEN_ON_LAST_PAGE is true, default is Date asc, ties by ID asc)
  const sortedRecords = useMemo(() => {
    const dir = sortDir === 'asc' ? 1 : -1;
    return [...filteredRecords].sort((a, b) => {
      if (sortKey === 'Date') {
        const ta = Date.parse(a.Date || '') || 0;
        const tb = Date.parse(b.Date || '') || 0;
        if (ta !== tb) return (ta - tb) * dir;
        return String(a.ID).localeCompare(String(b.ID)) * dir;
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
  }, [filteredRecords, sortKey, sortDir]);

  const totalPages = Math.max(1, Math.ceil(sortedRecords.length / PAGE_SIZE));
  const currentPage = Math.min(page, totalPages);

  // Open on the last page and scroll to the bottom on initial load when OPEN_ON_LAST_PAGE is true
  useEffect(() => {
    if (!OPEN_ON_LAST_PAGE || loading || didInitLastPageRef.current) return;
    if (sortedRecords.length === 0) return;
    didInitLastPageRef.current = true;
    shouldScrollBottomRef.current = true;
    setPage(totalPages);
  }, [loading, sortedRecords.length, totalPages]);

  // Reset to page 1 only when user modifies filters after initial mount
  useEffect(() => {
    if (!filtersInitializedRef.current) {
      filtersInitializedRef.current = true;
      return;
    }
    setPage(1);
  }, [search, dateFrom, dateTo, dropdownFilters]);

  // After adding a record, jump to the page of that new record
  useEffect(() => {
    if (!highlightId) return;
    const idx = sortedRecords.findIndex((r) => r.ID === highlightId);
    if (idx !== -1) {
      const targetPage = Math.floor(idx / PAGE_SIZE) + 1;
      setPage(targetPage);
    }
  }, [highlightId, sortedRecords]);

  const pageRows = useMemo(() => {
    const start = (currentPage - 1) * PAGE_SIZE;
    return sortedRecords.slice(start, start + PAGE_SIZE);
  }, [sortedRecords, currentPage]);

  // Perform scroll-to-bottom once the initial last page rows are rendered
  useEffect(() => {
    if (!shouldScrollBottomRef.current || loading || pageRows.length === 0) return;
    if (currentPage !== totalPages) return;
    shouldScrollBottomRef.current = false;
    window.requestAnimationFrame(() => {
      if (tableScrollRef.current) {
        tableScrollRef.current.scrollTop = tableScrollRef.current.scrollHeight;
      }
    });
  }, [currentPage, totalPages, pageRows.length, loading]);

  // Scroll the newly added highlighted row/card into view
  useEffect(() => {
    if (!highlightId) return;
    window.requestAnimationFrame(() => {
      const target = isMobile ? highlightedCardRef.current : highlightedRowRef.current;
      target?.scrollIntoView({
        behavior: 'smooth',
        block: 'center',
      });
    });
  }, [highlightId, currentPage, pageRows, isMobile]);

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

  const handleSortClick = (key: SortKey) => {
    if (sortKey === key) {
      setSortDir((prev) => (prev === 'asc' ? 'desc' : 'asc'));
    } else {
      setSortKey(key);
      setSortDir('asc');
    }
  };

  const handleClearFilters = () => {
    setSearch('');
    setDateFrom('');
    setDateTo('');
    setDropdownFilters({
      Buyer: [],
      Customer: [],
      CTS: [],
      Tracking: [],
      Categories: [],
      'Color Origin': [],
    });
  };

  const updateDropdownFilter = (key: HelperKey, next: string[]) => {
    setDropdownFilters((prev) => ({ ...prev, [key]: next }));
  };

  const selectedSet = useMemo(() => new Set(selectedIds), [selectedIds]);

  const selectedRecords = useMemo(() => {
    const map = new Map(records.map((r) => [r.ID, r]));
    const result: ColorRecord[] = [];
    for (const id of selectedIds) {
      const found = map.get(id);
      if (found) result.push(found);
    }
    return result;
  }, [records, selectedIds]);

  const selectedOnPageCount = useMemo(
    () => pageRows.filter((r) => selectedSet.has(r.ID)).length,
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

  const handleToggleRow = (id: string) => {
    if (selectedSet.has(id)) {
      setSelectedIds((prev) => prev.filter((item) => item !== id));
      setSelectLimitMsg('');
      return;
    }
    if (selectedIds.length >= MAX_SELECT) {
      setSelectLimitMsg(`You can select up to ${MAX_SELECT} records at a time.`);
      return;
    }
    setSelectLimitMsg('');
    setSelectedIds((prev) => [...prev, id]);
  };

  const handleTogglePageAll = () => {
    if (allOnPageSelected) {
      const pageIdSet = new Set(pageRows.map((r) => r.ID));
      setSelectedIds((prev) => prev.filter((id) => !pageIdSet.has(id)));
      setSelectLimitMsg('');
      return;
    }
    const toAdd = pageRows
      .map((r) => r.ID)
      .filter((id) => !selectedSet.has(id));
    if (selectedIds.length + toAdd.length > MAX_SELECT) {
      setSelectLimitMsg(`You can select up to ${MAX_SELECT} records at a time.`);
      return;
    }
    setSelectLimitMsg('');
    setSelectedIds((prev) => [...prev, ...toAdd]);
  };

  const handleClearSelection = () => {
    setSelectedIds([]);
    setSelectLimitMsg('');
  };

  const handleSingleDeleteConfirm = async (record: ColorRecord) => {
    const res = await onDeleteRecord(record);
    if (res.ok) {
      setSelectedIds((prev) => prev.filter((id) => id !== record.ID));
    }
    return res;
  };

  const handleBulkDeleteConfirm = async (ids: string[]) => {
    const res = await onBulkDelete(ids);
    if (res.ok) {
      setSelectedIds([]);
      setSelectLimitMsg('');
    }
    return res;
  };

  const selectedCount = selectedIds.length;
  const noDataToExport = loading || records.length === 0;

  const handleExportMasterData = async () => {
    if (exporting || noDataToExport) return;
    setExportError('');
    setExporting(true);
    try {
      await new Promise<void>((resolve) => {
        window.setTimeout(resolve, 16);
      });
      exportMasterDataToExcel(records);
    } catch {
      setExportError('Export failed, please try again');
    } finally {
      setExporting(false);
    }
  };

  if (loading) {
    return (
      <div className="glass-card">
        <div className="skeleton-block skel-bar mb-4" />
        <div className="skeleton-block skel-filters mb-4" />
        <div className="skeleton-block skel-table" />
      </div>
    );
  }

  if (isMobile) {
    return (
      <div
        className={
          showMultiSelect && selectedCount > 0
            ? 'mobile-master-wrap mobile-has-selection-bar'
            : 'mobile-master-wrap'
        }
      >
        <div className="glass-card mobile-master-controls">
          <div className="mobile-master-header">
            <div className="text-sm font-semibold text-dark">
              Showing {filteredRecords.length} of {records.length} records
            </div>
            <button
              type="button"
              className="btn-glass mobile-refresh-btn"
              onClick={onRefresh}
              disabled={refreshing}
            >
              <RefreshCw size={15} className={refreshing ? 'animate-spin' : ''} />
              <span>Refresh</span>
            </button>
          </div>

          <div className="filter-field">
            <input
              type="text"
              className="glass-input"
              placeholder="Search all columns..."
              aria-label="Search"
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
                onChange={(e) => setSortKey(e.target.value as SortKey)}
              >
                {MOBILE_SORT_OPTIONS.map((opt) => (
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
                  <span className="filter-label">Date from</span>
                  <input
                    type="date"
                    className="glass-input"
                    value={dateFrom}
                    onChange={(e) => setDateFrom(e.target.value)}
                  />
                </div>

                <div className="filter-field">
                  <span className="filter-label">Date to</span>
                  <input
                    type="date"
                    className="glass-input"
                    value={dateTo}
                    onChange={(e) => setDateTo(e.target.value)}
                  />
                </div>
              </div>

              <div className="mobile-filters-two-col">
                {DROPDOWN_KEYS.map((key) => (
                  <MultiSelectFilter
                    key={key}
                    label={key}
                    options={dropdownOptions[key]}
                    selected={dropdownFilters[key]}
                    onChange={(next) => updateDropdownFilter(key, next)}
                  />
                ))}
              </div>
            </div>
          )}

          <div className="mobile-master-actions">
            {ENABLE_EXPORT_MASTERDATA && (
              <button
                type="button"
                className="btn-glass mobile-action-btn mobile-export-btn"
                onClick={() => void handleExportMasterData()}
                disabled={exporting || noDataToExport}
                title={noDataToExport ? 'No data to export' : undefined}
              >
                <Download size={15} />
                <span>{exporting ? 'Exporting...' : 'Export'}</span>
              </button>
            )}

            <button
              type="button"
              className="btn-glass mobile-action-btn"
              onClick={handleClearFilters}
            >
              Clear filters
            </button>

            {showUpload && (
              <button
                type="button"
                className="btn-glass btn-upload-entry mobile-action-btn mobile-upload-btn"
                onClick={() => setUploadModalOpen(true)}
              >
                <Upload size={15} />
                <span>Upload data</span>
              </button>
            )}

            {isLoggedIn && (
              <button
                type="button"
                className="btn-primary mobile-action-btn"
                onClick={() =>
                  setFormModal({ open: true, mode: 'add', record: null })
                }
              >
                + Add record
              </button>
            )}
          </div>

          {ENABLE_EXPORT_MASTERDATA && exportError && (
            <div className="master-export-error" role="alert">
              {exportError}
            </div>
          )}
        </div>

        <div className="mobile-records-list">
          {pageRows.length === 0 ? (
            <div className="glass-card mobile-record-card text-center py-8 text-muted">
              No record found
            </div>
          ) : (
            pageRows.map((rec) => {
              const isHighlighted = highlightId === rec.ID;
              const isSelected = showMultiSelect && selectedSet.has(rec.ID);
              const buyerCustomer = [rec.Buyer, rec.Customer]
                .map((v) => String(v ?? '').trim())
                .filter(Boolean)
                .join(' · ');
              const trackingVal = String(rec.Tracking ?? '').trim();
              const categoriesVal = String(rec.Categories ?? '').trim();
              const ctsVal = String(rec.CTS ?? '').trim();
              const qtyVal = String(rec['Quantity (pcs)'] ?? '').trim();
              const colorOriginVal = String(rec['Color Origin'] ?? '').trim();
              const setSamplesVal = String(rec['Set samples'] ?? '').trim();
              const remarkVal = String(rec.Remark ?? '').trim();

              const cardClassName = [
                'glass-card',
                'mobile-record-card',
                isHighlighted ? 'row-highlight' : '',
                isSelected ? 'row-selected' : '',
              ]
                .filter(Boolean)
                .join(' ');

              return (
                <div
                  key={rec.ID}
                  ref={isHighlighted ? highlightedCardRef : null}
                  className={cardClassName}
                >
                  <div className="mobile-record-top">
                    <div className="mobile-record-title-group">
                      {showMultiSelect && (
                        <label className="mobile-card-checkbox-wrap">
                          <input
                            type="checkbox"
                            className="row-checkbox"
                            checked={isSelected}
                            onChange={() => handleToggleRow(rec.ID)}
                            aria-label={`Select ${rec['Color name']}`}
                          />
                        </label>
                      )}
                      <div className="mobile-record-name">{rec['Color name']}</div>
                    </div>
                    <div className="mobile-record-date font-mono-num">
                      {formatDateDDMMYYYY(rec.Date)}
                    </div>
                  </div>

                  {buyerCustomer && (
                    <div className="mobile-record-sub">{buyerCustomer}</div>
                  )}

                  <div className="mobile-record-chips">
                    {trackingVal && (
                      <span className="mobile-record-chip">{trackingVal}</span>
                    )}
                    {categoriesVal && (
                      <span className="mobile-record-chip">{categoriesVal}</span>
                    )}
                    {ctsVal && <span className="mobile-record-chip">{ctsVal}</span>}
                    {qtyVal !== '' && (
                      <span className="mobile-record-chip">Qty {qtyVal}</span>
                    )}
                  </div>

                  {colorOriginVal && (
                    <div className="mobile-record-meta">
                      Color Origin: {colorOriginVal}
                    </div>
                  )}
                  {setSamplesVal && (
                    <div className="mobile-record-meta">
                      Set samples: {setSamplesVal}
                    </div>
                  )}
                  {remarkVal && (
                    <div className="mobile-record-meta">Remark: {remarkVal}</div>
                  )}

                  {isLoggedIn && (
                    <div className="mobile-record-actions">
                      <button
                        type="button"
                        className="action-icon-btn mobile-card-icon-btn"
                        title="Edit"
                        aria-label="Edit"
                        onClick={() =>
                          setFormModal({ open: true, mode: 'edit', record: rec })
                        }
                      >
                        <Pencil size={16} />
                      </button>
                      <button
                        type="button"
                        className="action-icon-btn action-icon-delete mobile-card-icon-btn"
                        title="Delete"
                        aria-label="Delete"
                        onClick={() => setDeleteTarget(rec)}
                      >
                        <Trash2 size={16} />
                      </button>
                    </div>
                  )}
                </div>
              );
            })
          )}
        </div>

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

        {showMultiSelect && selectedCount > 0 && (
          <div className="mobile-selection-bar">
            {selectLimitMsg && (
              <div className="selection-bar-error">{selectLimitMsg}</div>
            )}
            <div className="mobile-selection-bar-row">
              <span className="selection-count font-mono-num">
                {selectedCount} selected
              </span>
              <button
                type="button"
                className="btn-bulk-delete-outline mobile-bar-btn"
                onClick={() => setBulkDeleteOpen(true)}
              >
                Delete ({selectedCount})
              </button>
              <button
                type="button"
                className="selection-clear-link mobile-bar-clear"
                onClick={handleClearSelection}
              >
                Clear
              </button>
            </div>
          </div>
        )}

        <RecordFormModal
          isOpen={formModal.open}
          mode={formModal.mode}
          initialRecord={formModal.record}
          helpers={helpers}
          onClose={() => setFormModal((prev) => ({ ...prev, open: false }))}
          onSubmit={onSaveRecord}
        />

        <DeleteConfirmModal
          record={deleteTarget}
          onClose={() => setDeleteTarget(null)}
          onConfirm={handleSingleDeleteConfirm}
        />

        {showMultiSelect && (
          <BulkDeleteConfirmModal
            isOpen={bulkDeleteOpen}
            records={selectedRecords}
            onClose={() => setBulkDeleteOpen(false)}
            onConfirm={handleBulkDeleteConfirm}
          />
        )}

        {showUpload && (
          <UploadDataModal
            isOpen={uploadModalOpen}
            helpers={helpers}
            records={records}
            onClose={() => setUploadModalOpen(false)}
            onImport={onUploadBatch}
          />
        )}
      </div>
    );
  }

  return (
    <div className="glass-card">
      {/* Toolbar */}
      <div className="master-toolbar">
        <div className="text-sm font-semibold text-dark">
          Showing {filteredRecords.length} of {records.length} records
        </div>

        <div className="flex items-center gap-2 flex-wrap">
          {ENABLE_EXPORT_MASTERDATA && (
            <button
              type="button"
              className="btn-glass"
              onClick={() => void handleExportMasterData()}
              disabled={exporting || noDataToExport}
              title={noDataToExport ? 'No data to export' : undefined}
            >
              <Download size={16} />
              <span>{exporting ? 'Exporting...' : 'Export Master Data'}</span>
            </button>
          )}

          <button
            type="button"
            className="btn-glass"
            onClick={handleClearFilters}
          >
            Clear filters
          </button>

          <button
            type="button"
            className="btn-glass"
            onClick={onRefresh}
            disabled={refreshing}
          >
            <RefreshCw size={16} className={refreshing ? 'animate-spin' : ''} />
            <span>Refresh</span>
          </button>

          {showUpload && (
            <button
              type="button"
              className="btn-glass btn-upload-entry"
              onClick={() => setUploadModalOpen(true)}
            >
              <Upload size={16} />
              <span>Upload data</span>
            </button>
          )}

          {isLoggedIn && (
            <button
              type="button"
              className="btn-primary"
              onClick={() =>
                setFormModal({ open: true, mode: 'add', record: null })
              }
            >
              + Add record
            </button>
          )}
        </div>
      </div>

      {ENABLE_EXPORT_MASTERDATA && exportError && (
        <div className="master-export-error mb-3" role="alert">
          {exportError}
        </div>
      )}

      {/* Filters */}
      <div className="master-filters-grid">
        <div className="filter-field">
          <span className="filter-label">Search</span>
          <input
            type="text"
            className="glass-input"
            placeholder="Search all columns..."
            value={search}
            onChange={(e) => setSearch(e.target.value)}
          />
        </div>

        <div className="filter-field">
          <span className="filter-label">Date from</span>
          <input
            type="date"
            className="glass-input"
            value={dateFrom}
            onChange={(e) => setDateFrom(e.target.value)}
          />
        </div>

        <div className="filter-field">
          <span className="filter-label">Date to</span>
          <input
            type="date"
            className="glass-input"
            value={dateTo}
            onChange={(e) => setDateTo(e.target.value)}
          />
        </div>

        {DROPDOWN_KEYS.map((key) => (
          <MultiSelectFilter
            key={key}
            label={key}
            options={dropdownOptions[key]}
            selected={dropdownFilters[key]}
            onChange={(next) => updateDropdownFilter(key, next)}
          />
        ))}
      </div>

      {/* Selection bar above table */}
      {showMultiSelect && selectedCount > 0 && (
        <div className="glass-box selection-bar">
          <div className="selection-bar-main">
            <span className="selection-count font-mono-num">
              {selectedCount} selected
            </span>

            <button
              type="button"
              className="btn-bulk-delete-outline"
              onClick={() => setBulkDeleteOpen(true)}
            >
              Delete ({selectedCount})
            </button>

            <button
              type="button"
              className="selection-clear-link"
              onClick={handleClearSelection}
            >
              Clear selection
            </button>
          </div>

          {selectLimitMsg && (
            <div className="selection-bar-error">{selectLimitMsg}</div>
          )}
        </div>
      )}

      {/* Data Table */}
      <div className="master-table-scroll" ref={tableScrollRef}>
        <table className="data-table">
          <thead>
            <tr>
              {showMultiSelect && (
                <th className="checkbox-col">
                  <input
                    ref={headerCheckboxRef}
                    type="checkbox"
                    className="row-checkbox"
                    checked={allOnPageSelected}
                    onChange={handleTogglePageAll}
                    aria-label="Select all records on this page"
                  />
                </th>
              )}
              {COLUMNS.map((col) => {
                const isSorted = sortKey === col;
                return (
                  <th key={col}>
                    <button
                      type="button"
                      className="th-sort-btn"
                      onClick={() => handleSortClick(col)}
                    >
                      <span>{col}</span>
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
              {isLoggedIn && <th />}
            </tr>
          </thead>
          <tbody>
            {pageRows.length === 0 ? (
              <tr>
                <td
                  colSpan={11 + (isLoggedIn ? 1 : 0) + (showMultiSelect ? 1 : 0)}
                  className="text-center py-8"
                >
                  No record found
                </td>
              </tr>
            ) : (
              pageRows.map((rec) => {
                const isHighlighted = highlightId === rec.ID;
                const isSelected = showMultiSelect && selectedSet.has(rec.ID);
                const rowClassName = [
                  isHighlighted ? 'row-highlight' : '',
                  isSelected ? 'row-selected' : '',
                ]
                  .filter(Boolean)
                  .join(' ');
                return (
                  <tr
                    key={rec.ID}
                    ref={isHighlighted ? highlightedRowRef : null}
                    className={rowClassName}
                  >
                    {showMultiSelect && (
                      <td className="checkbox-col">
                        <input
                          type="checkbox"
                          className="row-checkbox"
                          checked={isSelected}
                          onChange={() => handleToggleRow(rec.ID)}
                          aria-label={`Select ${rec['Color name']}`}
                        />
                      </td>
                    )}
                    <td className="whitespace-nowrap font-mono-num">
                      {formatDateDDMMYYYY(rec.Date)}
                    </td>
                    <td>{rec['Color name']}</td>
                    <td>{rec.Buyer}</td>
                    <td>{rec.Customer}</td>
                    <td>{rec.CTS}</td>
                    <td className="text-right font-mono-num">
                      {rec['Quantity (pcs)']}
                    </td>
                    <td>{rec['Set samples']}</td>
                    <td>{rec.Tracking}</td>
                    <td>{rec.Categories}</td>
                    <td>{rec['Color Origin']}</td>
                    <td>{rec.Remark}</td>
                    {isLoggedIn && (
                      <td className="whitespace-nowrap">
                        <div className="flex items-center gap-1.5">
                          <button
                            type="button"
                            className="action-icon-btn"
                            title="Edit"
                            aria-label="Edit"
                            onClick={() =>
                              setFormModal({ open: true, mode: 'edit', record: rec })
                            }
                          >
                            <Pencil size={15} />
                          </button>
                          <button
                            type="button"
                            className="action-icon-btn action-icon-delete"
                            title="Delete"
                            aria-label="Delete"
                            onClick={() => setDeleteTarget(rec)}
                          >
                            <Trash2 size={15} />
                          </button>
                        </div>
                      </td>
                    )}
                  </tr>
                );
              })
            )}
          </tbody>
        </table>
      </div>

      {/* Pagination */}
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

      <RecordFormModal
        isOpen={formModal.open}
        mode={formModal.mode}
        initialRecord={formModal.record}
        helpers={helpers}
        onClose={() => setFormModal((prev) => ({ ...prev, open: false }))}
        onSubmit={onSaveRecord}
      />

      <DeleteConfirmModal
        record={deleteTarget}
        onClose={() => setDeleteTarget(null)}
        onConfirm={handleSingleDeleteConfirm}
      />

      {showMultiSelect && (
        <BulkDeleteConfirmModal
          isOpen={bulkDeleteOpen}
          records={selectedRecords}
          onClose={() => setBulkDeleteOpen(false)}
          onConfirm={handleBulkDeleteConfirm}
        />
      )}

      {showUpload && (
        <UploadDataModal
          isOpen={uploadModalOpen}
          helpers={helpers}
          records={records}
          onClose={() => setUploadModalOpen(false)}
          onImport={onUploadBatch}
        />
      )}
    </div>
  );
}
