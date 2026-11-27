import React, { useEffect, useState } from 'react';
import { X } from 'lucide-react';
import type { ColorRecord } from '../types';
import { formatDateDDMMYYYY } from '../utils/dataUtils';

interface DeleteConfirmModalProps {
  record: ColorRecord | null;
  onClose: () => void;
  onConfirm: (record: ColorRecord) => Promise<{ ok: boolean; message?: string }>;
}

export default function DeleteConfirmModal({
  record,
  onClose,
  onConfirm,
}: DeleteConfirmModalProps) {
  const [deleting, setDeleting] = useState(false);
  const [error, setError] = useState('');

  useEffect(() => {
    setDeleting(false);
    setError('');
  }, [record]);

  if (!record) return null;

  const handleDelete = async () => {
    setDeleting(true);
    setError('');
    try {
      const res = await onConfirm(record);
      if (res.ok) {
        onClose();
      } else if (res.message) {
        setError(res.message);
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
      aria-label="Delete this record?"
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

        <h3 className="m-0 mb-3 text-lg font-bold text-dark">
          Delete this record?
        </h3>

        <div className="glass-box p-3 mb-4 text-sm flex flex-col gap-1.5">
          <div>
            <strong>Date:</strong> {formatDateDDMMYYYY(record.Date)}
          </div>
          <div>
            <strong>Color name:</strong> {record['Color name']}
          </div>
          <div>
            <strong>Customer:</strong> {record.Customer}
          </div>
        </div>

        {error && <div className="field-error mb-3">{error}</div>}

        <div className="sheet-actions flex items-center justify-end gap-2">
          <button
            type="button"
            className="btn-glass"
            onClick={onClose}
            disabled={deleting}
          >
            Cancel
          </button>
          <button
            type="button"
            className="btn-danger"
            onClick={() => void handleDelete()}
            disabled={deleting}
          >
            {deleting ? 'Deleting...' : 'Delete'}
          </button>
        </div>
      </div>
    </div>
  );
}
