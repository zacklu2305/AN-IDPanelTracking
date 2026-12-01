import React, { useEffect, useState } from 'react';
import { X } from 'lucide-react';
import type { PptxSelection } from '../types';
import { ENABLE_ENTIRE_REPORT } from '../utils/exportPptx';

interface PptxDialogProps {
  isOpen: boolean;
  onClose: () => void;
  onDownload: (selection: PptxSelection) => Promise<void>;
  onDownloadEntireReport?: () => Promise<void>;
}

const DEFAULT_SELECTION: PptxSelection = {
  rateByMonth: true,
  copyAndDevelop: true,
  ytdStatus: true,
  top10Matching: true,
  top10Commercial: true,
  rejectTable: true,
};

const ITEMS: Array<{ key: keyof PptxSelection; label: string }> = [
  { key: 'rateByMonth', label: '% Successful & Approve Rate New Color' },
  { key: 'copyAndDevelop', label: 'Color Panel Copy and Develop' },
  { key: 'ytdStatus', label: 'YTD New Color Status' },
  { key: 'top10Matching', label: 'Top 10 Customers of Color Matching' },
  { key: 'top10Commercial', label: 'Top 10 Customers Commercial Rate' },
  { key: 'rejectTable', label: 'Reject table' },
];

export default function PptxDialog({
  isOpen,
  onClose,
  onDownload,
  onDownloadEntireReport,
}: PptxDialogProps) {
  const [selection, setSelection] = useState<PptxSelection>(DEFAULT_SELECTION);
  const [preparingAction, setPreparingAction] = useState<'download' | 'entire' | null>(
    null
  );
  const [error, setError] = useState('');

  const preparing = preparingAction !== null;

  useEffect(() => {
    if (isOpen) {
      setSelection(DEFAULT_SELECTION);
      setPreparingAction(null);
      setError('');
    }
  }, [isOpen]);

  if (!isOpen) return null;

  const toggle = (key: keyof PptxSelection) => {
    setSelection((prev) => ({ ...prev, [key]: !prev[key] }));
  };

  const handleDownload = async () => {
    setPreparingAction('download');
    setError('');
    try {
      await onDownload(selection);
      onClose();
    } catch (err) {
      const msg =
        err instanceof Error && err.message
          ? err.message
          : 'Failed to build PowerPoint file.';
      setError(msg);
    } finally {
      setPreparingAction(null);
    }
  };

  const handleDownloadEntireReport = async () => {
    if (!onDownloadEntireReport) return;
    setPreparingAction('entire');
    setError('');
    try {
      await onDownloadEntireReport();
      onClose();
    } catch (err) {
      const msg =
        err instanceof Error && err.message
          ? err.message
          : 'Failed to build PowerPoint file.';
      setError(msg);
    } finally {
      setPreparingAction(null);
    }
  };

  const showEntireReportBtn = ENABLE_ENTIRE_REPORT && Boolean(onDownloadEntireReport);

  return (
    <div
      className="modal-backdrop"
      role="dialog"
      aria-modal="true"
      aria-label="Download PPTX"
    >
      <div className="glass-card modal-dialog">
        <button
          type="button"
          className="modal-close-btn"
          onClick={onClose}
          disabled={preparing}
          aria-label="Close"
        >
          <X size={18} />
        </button>

        <h3 className="m-0 mb-3 text-lg font-bold text-dark">
          Download PPTX
        </h3>

        <div className="glass-box p-3 mb-4 flex flex-col gap-2">
          {ITEMS.map((item) => (
            <label
              key={item.key}
              className="flex items-center gap-3 text-sm cursor-pointer py-1"
            >
              <input
                type="checkbox"
                checked={selection[item.key]}
                onChange={() => toggle(item.key)}
                disabled={preparing}
                className="w-4 h-4 accent-[#00227A]"
              />
              <span>{item.label}</span>
            </label>
          ))}
        </div>

        {error && <div className="field-error mb-3">{error}</div>}

        <div
          className={
            showEntireReportBtn
              ? 'pptx-dialog-actions'
              : 'flex items-center justify-end gap-2'
          }
        >
          <button
            type="button"
            className="btn-glass"
            onClick={onClose}
            disabled={preparing}
          >
            Cancel
          </button>
          <button
            type="button"
            className="btn-primary"
            onClick={() => void handleDownload()}
            disabled={preparing}
          >
            {preparingAction === 'download' ? 'Preparing...' : 'Download'}
          </button>
          {showEntireReportBtn && (
            <button
              type="button"
              className="btn-secondary-navy"
              onClick={() => void handleDownloadEntireReport()}
              disabled={preparing}
            >
              {preparingAction === 'entire'
                ? 'Preparing...'
                : 'Download Entire Report'}
            </button>
          )}
        </div>
      </div>
    </div>
  );
}
