import React, { useEffect, useState } from 'react';
import { X } from 'lucide-react';
import type { ColorRecord } from '../types';

interface BulkDeleteConfirmModalProps {
  isOpen: boolean;
  records: ColorRecord[];
  onClose: () => void;
  onConfirm: (ids: string[]) => Promise<{ ok: boolean; message?: string }>;
}

export default function BulkDeleteConfirmModal({
  isOpen,
  records,
  onClose,
  onConfirm,
}: BulkDeleteConfirmModalProps) {
  const [deleting, setDeleting] = useState(false);
  const [error, setError] = useState('');

  useEffect(() => {
    if (isOpen) {
      setDeleting(false);
      setError('');
    }
  }, [isOpen]);

  if (!isOpen || records.length === 0) return null;

  const count = records.length;
  const previewRecords = records.slice(0, 5);
  const extraCount = count - previewRecords.length;

  const handleConfirm = async () => {
    setDeleting(true);
    setError('');
    try {
      const res = await onConfirm(records.map((r) => r.ID));
      if (res.ok) {
        onClose();
      } else {
        setError(res.message || 'Failed to delete records.');
      }
    } finally {
      setDeleting(false);
    }
  };

  return (
    <div
      className="modal-backdrop modal-backdrop-sheet"
      role="dialog"
      aria-modal="true"
      aria-label={`Delete ${count} records?`}
    >
      <div className="glass-card modal-dialog delete-modal">
        <button
          type="button"
          className="modal-close-btn"
          onClick={onClose}
          disabled={deleting}
          aria-label="Close"
        >
          <X size={18} />
        </button>

        <h3 className="m-0 mb-2 text-lg font-bold text-dark">
          Delete {count} records?
        </h3>

        <p className="m-0 mb-3 text-sm bin-subtitle">
          They will be moved to the Recycle Bin and kept for 90 days. You can restore them from there.
        </p>

        <div className="glass-box p-3 mb-4 text-sm flex flex-col gap-1.5">
          {previewRecords.map((rec) => (
            <div key={rec.ID} className="bulk-preview-item">
              {rec['Color name']} ({rec.ID})
            </div>
          ))}
          {extraCount > 0 && (
            <div className="bulk-preview-more">+ {extraCount} more</div>
          )}
        </div>

        {error && <div className="field-error mb-3">{error}</div>}

        <div className="sheet-actions flex items-center justify-end gap-2">
          <button
            type="button"
            className="btn-glass bin-modal-btn"
            onClick={onClose}
            disabled={deleting}
          >
            Cancel
          </button>
          <button
            type="button"
            className="btn-bulk-danger bin-modal-btn"
            onClick={() => void handleConfirm()}
            disabled={deleting}
          >
            {deleting ? 'Deleting...' : 'Delete'}
          </button>
        </div>
      </div>
    </div>
  );
}
