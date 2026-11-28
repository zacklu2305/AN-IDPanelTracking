import React, { useEffect, useRef, useState } from 'react';
import { X } from 'lucide-react';
import type { ColorRecord, HelperLists, UploadRecordPayload } from '../types';
import { formatDateDDMMYYYY } from '../utils/dataUtils';
import {
  downloadUploadErrorReport,
  downloadUploadTemplate,
  parseUploadFile,
  type UploadParseResult,
} from '../utils/uploadUtils';

interface UploadDataModalProps {
  isOpen: boolean;
  helpers: HelperLists;
  records: ColorRecord[];
  onClose: () => void;
  onImport: (
    fileName: string,
    rows: UploadRecordPayload[]
  ) => Promise<{ ok: boolean; message?: string }>;
}

const PREVIEW_LIMIT = 20;

export default function UploadDataModal({
  isOpen,
  helpers,
  records,
  onClose,
  onImport,
}: UploadDataModalProps) {
  const [result, setResult] = useState<UploadParseResult | null>(null);
  const [parsing, setParsing] = useState(false);
  const [importing, setImporting] = useState(false);
  const [serverError, setServerError] = useState('');
  const [isMobile, setIsMobile] = useState<boolean>(() =>
    typeof window !== 'undefined'
      ? window.matchMedia('(max-width: 767px)').matches
      : false
  );

  const fileInputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    const mq = window.matchMedia('(max-width: 767px)');
    const onChange = (e: MediaQueryListEvent) => setIsMobile(e.matches);
    setIsMobile(mq.matches);
    mq.addEventListener('change', onChange);
    return () => mq.removeEventListener('change', onChange);
  }, []);

  useEffect(() => {
    if (isOpen) {
      setResult(null);
      setParsing(false);
      setImporting(false);
      setServerError('');
      if (fileInputRef.current) {
        fileInputRef.current.value = '';
      }
    }
  }, [isOpen]);

  if (!isOpen) return null;

  const triggerFilePicker = () => {
    if (importing || parsing) return;
    if (fileInputRef.current) {
      fileInputRef.current.value = '';
      fileInputRef.current.click();
    }
  };

  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setParsing(true);
    setServerError('');
    setResult(null);
    try {
      const parsed = await parseUploadFile(file, helpers, records);
      setResult(parsed);
    } finally {
      setParsing(false);
    }
  };

  const handleImportClick = async () => {
    if (!result || result.fatalError || result.errors.length > 0 || result.rows.length === 0) {
      return;
    }
    setImporting(true);
    setServerError('');
    try {
      const res = await onImport(result.fileName, result.rows);
      if (res.ok) {
        onClose();
      } else {
        setServerError(res.message || 'Failed to import records.');
      }
    } finally {
      setImporting(false);
    }
  };

  const hasResult = Boolean(result && !result.fatalError);
  const errorCount = result ? result.errors.length : 0;
  const warningCount = result ? result.warnings.length : 0;
  const rowCount = result ? result.totalRows : 0;
  const previewRows = result ? result.rows.slice(0, PREVIEW_LIMIT) : [];

  return (
    <div
      className="modal-backdrop modal-backdrop-sheet"
      role="dialog"
      aria-modal="true"
      aria-label="Upload data"
    >
      <div className="glass-card upload-modal">
        <button
          type="button"
          className="modal-close-btn"
          onClick={onClose}
          disabled={importing}
          aria-label="Close"
        >
          <X size={18} />
        </button>

        <h3 className="m-0 mb-4 pr-10 text-lg font-bold text-dark">
          Upload data
        </h3>

        <div className="upload-modal-body">
          {/* STEP 1 */}
          <div className="glass-box upload-step-box">
            <div className="upload-step-row">
              <span className="upload-step-text">
                1. Download the template, fill it in, then upload it.
              </span>
              <button
                type="button"
                className="btn-glass upload-action-btn"
                onClick={() => downloadUploadTemplate(helpers, records)}
                disabled={importing}
              >
                Download template
              </button>
            </div>
          </div>

          {/* STEP 2 */}
          <div className="glass-box upload-step-box">
            <div className="upload-step-row">
              <div className="upload-file-info">
                <span className="upload-step-text">2. Choose your file</span>
                {result && (
                  <span className="upload-file-name">{result.fileName}</span>
                )}
                {parsing && (
                  <span className="upload-file-name">Reading file...</span>
                )}
              </div>

              <input
                ref={fileInputRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                className="hidden"
                disabled={importing || parsing}
                onChange={(e) => void handleFileChange(e)}
              />

              <button
                type="button"
                className="btn-glass upload-action-btn"
                onClick={triggerFilePicker}
                disabled={importing || parsing}
              >
                Choose file
              </button>
            </div>

            {result && result.ignoredColumns.length > 0 && (
              <div className="upload-ignored-note">
                Ignored columns: {result.ignoredColumns.join(', ')}
              </div>
            )}
          </div>

          {/* Fatal file-level error */}
          {result && result.fatalError && (
            <div className="upload-panel-error" role="alert">
              <div className="upload-panel-title">{result.fatalError}</div>
              <div className="mt-3">
                <button
                  type="button"
                  className="btn-glass upload-action-btn"
                  onClick={triggerFilePicker}
                  disabled={importing}
                >
                  Choose another file
                </button>
              </div>
            </div>
          )}

          {/* Result Area */}
          {hasResult && result && (
            <div className="upload-result-area">
              {/* Summary line with 3 counter chips */}
              <div className="upload-summary-chips">
                <span className="upload-chip upload-chip-ok font-mono-num">
                  {rowCount} rows read
                </span>
                <span
                  className={
                    errorCount > 0
                      ? 'upload-chip upload-chip-error font-mono-num'
                      : 'upload-chip upload-chip-ok font-mono-num'
                  }
                >
                  {errorCount} errors
                </span>
                <span
                  className={
                    warningCount > 0
                      ? 'upload-chip upload-chip-warn font-mono-num'
                      : 'upload-chip upload-chip-ok font-mono-num'
                  }
                >
                  {warningCount} warnings
                </span>
              </div>

              {/* Blocking Errors Panel */}
              {errorCount > 0 && (
                <div className="upload-panel-error" role="alert">
                  <div className="upload-panel-title">
                    Import is blocked. Fix these problems in your file and upload it again. Nothing was imported.
                  </div>

                  <div className="upload-issues-scroll">
                    <table className="data-table upload-issues-table">
                      <thead>
                        <tr>
                          <th>Row</th>
                          <th>Column</th>
                          <th>Problem</th>
                        </tr>
                      </thead>
                      <tbody>
                        {result.errors.map((err, idx) => (
                          <tr key={`${err.row}-${err.column}-${idx}`}>
                            <td className="whitespace-nowrap font-mono-num">
                              {err.row}
                            </td>
                            <td className="whitespace-nowrap">{err.column}</td>
                            <td>{err.problem}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>

                  <div className="upload-panel-actions">
                    <button
                      type="button"
                      className="btn-glass upload-action-btn"
                      onClick={() => downloadUploadErrorReport(result.errors)}
                    >
                      Download error report
                    </button>
                    <button
                      type="button"
                      className="btn-glass upload-action-btn"
                      onClick={triggerFilePicker}
                    >
                      Choose another file
                    </button>
                  </div>
                </div>
              )}

              {/* Warnings Panel */}
              {warningCount > 0 && (
                <div className="upload-panel-warn">
                  <div className="upload-panel-title">
                    Please check these warnings
                  </div>

                  <div className="upload-issues-scroll">
                    <table className="data-table upload-issues-table">
                      <thead>
                        <tr>
                          <th>Row</th>
                          <th>Column</th>
                          <th>Problem</th>
                        </tr>
                      </thead>
                      <tbody>
                        {result.warnings.map((warn, idx) => (
                          <tr key={`${warn.row}-${warn.column}-${idx}`}>
                            <td className="whitespace-nowrap font-mono-num">
                              {warn.row}
                            </td>
                            <td className="whitespace-nowrap">{warn.column}</td>
                            <td>{warn.problem}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}

              {/* Preview of first 20 cleaned rows */}
              <div className="upload-preview-section">
                <div className="upload-preview-header">
                  <span className="text-sm font-semibold text-dark">
                    Preview
                  </span>
                  {rowCount > PREVIEW_LIMIT && (
                    <span className="text-xs bin-subtitle font-mono-num">
                      Showing {PREVIEW_LIMIT} of {rowCount} rows
                    </span>
                  )}
                </div>

                {isMobile ? (
                  <div className="upload-mobile-preview-list">
                    {previewRows.map((row) => (
                      <div
                        key={row._row}
                        className="glass-box upload-mobile-preview-card"
                      >
                        <div className="upload-mobile-preview-top">
                          <span className="font-mono-num text-xs font-semibold bin-subtitle">
                            Row {row._row}
                          </span>
                          <span className="font-mono-num text-xs bin-subtitle">
                            {row.Date ? formatDateDDMMYYYY(row.Date) : ''}
                          </span>
                        </div>
                        <div className="text-sm font-semibold text-dark">
                          {row['Color name']}
                        </div>
                        <div className="text-xs bin-subtitle">
                          {[row.Buyer, row.Customer].filter(Boolean).join(' · ')}
                        </div>
                        <div className="upload-mobile-preview-meta">
                          {row.CTS && <span>CTS: {row.CTS}</span>}
                          <span className="font-mono-num">
                            Qty: {row['Quantity (pcs)']}
                          </span>
                          {row.Tracking && <span>{row.Tracking}</span>}
                          {row.Categories && <span>{row.Categories}</span>}
                        </div>
                      </div>
                    ))}
                  </div>
                ) : (
                  <div className="upload-preview-scroll">
                    <table className="data-table">
                      <thead>
                        <tr>
                          <th>Row</th>
                          <th>Date</th>
                          <th>Color name</th>
                          <th>Buyer</th>
                          <th>Customer</th>
                          <th>CTS</th>
                          <th>Quantity (pcs)</th>
                          <th>Tracking</th>
                          <th>Categories</th>
                        </tr>
                      </thead>
                      <tbody>
                        {previewRows.map((row) => (
                          <tr key={row._row}>
                            <td className="whitespace-nowrap font-mono-num">
                              {row._row}
                            </td>
                            <td className="whitespace-nowrap font-mono-num">
                              {row.Date ? formatDateDDMMYYYY(row.Date) : ''}
                            </td>
                            <td>{row['Color name']}</td>
                            <td>{row.Buyer}</td>
                            <td>{row.Customer}</td>
                            <td>{row.CTS}</td>
                            <td className="text-right font-mono-num">
                              {row['Quantity (pcs)']}
                            </td>
                            <td>{row.Tracking}</td>
                            <td>{row.Categories}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            </div>
          )}

          {/* Server error box */}
          {serverError && (
            <div className="upload-panel-error mt-3" role="alert">
              {serverError}
            </div>
          )}
        </div>

        {/* Bottom action bar */}
        <div className="sheet-actions upload-modal-footer">
          <button
            type="button"
            className="btn-glass upload-footer-btn"
            onClick={onClose}
            disabled={importing}
          >
            Close
          </button>

          {hasResult && errorCount > 0 ? (
            <button
              type="button"
              className="btn-upload-import upload-footer-btn"
              disabled
            >
              Import
            </button>
          ) : (
            <button
              type="button"
              className="btn-upload-import upload-footer-btn"
              disabled={!hasResult || rowCount === 0 || importing}
              onClick={() => void handleImportClick()}
            >
              {importing
                ? 'Importing...'
                : hasResult && rowCount > 0
                  ? `Import ${rowCount} records`
                  : 'Import'}
            </button>
          )}
        </div>
      </div>
    </div>
  );
}
