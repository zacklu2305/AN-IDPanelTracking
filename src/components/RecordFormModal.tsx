import React, { useEffect, useMemo, useRef, useState } from 'react';
import { X } from 'lucide-react';
import type { ColorRecord, HelperKey, HelperLists, RecordPayload } from '../types';
import { getTodayYYYYMMDD } from '../utils/dataUtils';

export interface RecordSaveResult {
  ok: boolean;
  unchanged?: boolean;
  message?: string;
}

interface RecordFormModalProps {
  isOpen: boolean;
  mode: 'add' | 'edit';
  initialRecord: ColorRecord | null;
  helpers: HelperLists;
  onClose: () => void;
  onSubmit: (
    mode: 'add' | 'edit',
    payload: RecordPayload,
    id?: string
  ) => Promise<RecordSaveResult>;
}

interface ComboFieldProps {
  label: string;
  required?: boolean;
  value: string;
  suggestions: string[];
  error?: string;
  disabled?: boolean;
  onChange: (val: string) => void;
}

function ComboField({
  label,
  required,
  value,
  suggestions,
  error,
  disabled,
  onChange,
}: ComboFieldProps) {
  const [open, setOpen] = useState(false);
  const wrapRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    if (!open) return;
    const handleClick = (e: MouseEvent) => {
      if (wrapRef.current && !wrapRef.current.contains(e.target as Node)) {
        setOpen(false);
      }
    };
    document.addEventListener('mousedown', handleClick);
    return () => document.removeEventListener('mousedown', handleClick);
  }, [open]);

  const filtered = useMemo(() => {
    const q = value.trim().toLowerCase();
    if (!q) return suggestions;
    return suggestions.filter((s) => s.toLowerCase().includes(q));
  }, [suggestions, value]);

  return (
    <div className="combo-wrap" ref={wrapRef}>
      <label className="field-label">
        {label}
        {required ? ' *' : ''}
      </label>
      <input
        type="text"
        value={value}
        disabled={disabled}
        onFocus={() => setOpen(true)}
        onChange={(e) => {
          onChange(e.target.value);
          setOpen(true);
        }}
        className={error ? 'glass-input glass-input-error' : 'glass-input'}
        autoComplete="off"
      />
      {open && !disabled && filtered.length > 0 && (
        <div className="combo-list">
          {filtered.map((item) => (
            <button
              key={item}
              type="button"
              className="combo-item"
              onMouseDown={(e) => {
                e.preventDefault();
                onChange(item);
                setOpen(false);
              }}
            >
              {item}
            </button>
          ))}
        </div>
      )}
      <div className="field-hint">Not in the list? Just type it.</div>
      {error && <div className="field-error">{error}</div>}
    </div>
  );
}

interface FormValues {
  Date: string;
  'Color name': string;
  Buyer: string;
  Customer: string;
  CTS: string;
  'Quantity (pcs)': string;
  'Set samples': string;
  Tracking: string;
  Categories: string;
  'Color Origin': string;
  Remark: string;
}

type FieldErrors = Partial<Record<keyof FormValues, string>>;

function buildInitialValues(mode: 'add' | 'edit', rec: ColorRecord | null): FormValues {
  if (mode === 'edit' && rec) {
    return {
      Date: rec.Date || '',
      'Color name': rec['Color name'] || '',
      Buyer: rec.Buyer || '',
      Customer: rec.Customer || '',
      CTS: rec.CTS || '',
      'Quantity (pcs)':
        rec['Quantity (pcs)'] === undefined || rec['Quantity (pcs)'] === null
          ? ''
          : String(rec['Quantity (pcs)']),
      'Set samples': rec['Set samples'] || '',
      Tracking: rec.Tracking || '',
      Categories: rec.Categories || '',
      'Color Origin': rec['Color Origin'] || '',
      Remark: rec.Remark || '',
    };
  }
  return {
    Date: getTodayYYYYMMDD(),
    'Color name': '',
    Buyer: '',
    Customer: '',
    CTS: '',
    'Quantity (pcs)': '',
    'Set samples': '',
    Tracking: '',
    Categories: '',
    'Color Origin': '',
    Remark: '',
  };
}

export default function RecordFormModal({
  isOpen,
  mode,
  initialRecord,
  helpers,
  onClose,
  onSubmit,
}: RecordFormModalProps) {
  const [values, setValues] = useState<FormValues>(() =>
    buildInitialValues(mode, initialRecord)
  );
  const [errors, setErrors] = useState<FieldErrors>({});
  const [serverMessage, setServerMessage] = useState('');
  const [saving, setSaving] = useState(false);

  useEffect(() => {
    if (isOpen) {
      setValues(buildInitialValues(mode, initialRecord));
      setErrors({});
      setServerMessage('');
      setSaving(false);
    }
  }, [isOpen, mode, initialRecord]);

  const completedRequiredCount = useMemo(() => {
    let count = 0;
    if (values.Date.trim()) count += 1;
    if (values['Color name'].trim()) count += 1;
    if (values.Buyer.trim()) count += 1;
    if (values.Customer.trim()) count += 1;
    const qtyStr = values['Quantity (pcs)'].trim();
    if (qtyStr !== '' && !Number.isNaN(Number(qtyStr)) && Number(qtyStr) >= 0) {
      count += 1;
    }
    if (values.Tracking.trim()) count += 1;
    if (values.Categories.trim()) count += 1;
    return count;
  }, [values]);

  if (!isOpen) return null;

  const setField = (key: keyof FormValues, val: string) => {
    setValues((prev) => ({ ...prev, [key]: val }));
    if (errors[key]) {
      setErrors((prev) => ({ ...prev, [key]: undefined }));
    }
    if (serverMessage) setServerMessage('');
  };

  const validate = (): FieldErrors => {
    const next: FieldErrors = {};
    if (!values.Date.trim()) next.Date = 'Date is required';
    if (!values['Color name'].trim()) next['Color name'] = 'Color name is required';
    if (!values.Buyer.trim()) next.Buyer = 'Buyer is required';
    if (!values.Customer.trim()) next.Customer = 'Customer is required';
    const qtyStr = values['Quantity (pcs)'].trim();
    if (qtyStr === '') {
      next['Quantity (pcs)'] = 'Quantity (pcs) is required';
    } else if (Number.isNaN(Number(qtyStr)) || Number(qtyStr) < 0) {
      next['Quantity (pcs)'] = 'Quantity (pcs) must be 0 or greater';
    }
    if (!values.Tracking.trim()) next.Tracking = 'Tracking is required';
    if (!values.Categories.trim()) next.Categories = 'Categories is required';
    return next;
  };

  const handleFormSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    const nextErrors = validate();
    if (Object.keys(nextErrors).length > 0) {
      setErrors(nextErrors);
      return;
    }

    const payload: RecordPayload = {
      Date: values.Date.trim(),
      'Color name': values['Color name'].trim(),
      Buyer: values.Buyer.trim(),
      Customer: values.Customer.trim(),
      CTS: values.CTS.trim(),
      'Quantity (pcs)': Number(values['Quantity (pcs)']),
      'Set samples': values['Set samples'].trim(),
      Tracking: values.Tracking.trim(),
      Categories: values.Categories.trim(),
      'Color Origin': values['Color Origin'].trim(),
      Remark: values.Remark.trim(),
    };

    setSaving(true);
    setServerMessage('');
    try {
      const result = await onSubmit(mode, payload, initialRecord?.ID);
      if (result.ok) {
        if (result.unchanged) {
          setServerMessage('No changes to save');
        } else {
          onClose();
        }
      } else if (result.message) {
        setServerMessage(result.message);
      }
    } finally {
      setSaving(false);
    }
  };

  const getSuggestions = (key: HelperKey) => helpers[key] || [];

  return (
    <div
      className="modal-backdrop modal-backdrop-sheet"
      role="dialog"
      aria-modal="true"
      aria-label={mode === 'add' ? 'Add record' : 'Edit record'}
    >
      <div className="glass-card record-modal">
        <button
          type="button"
          className="modal-close-btn"
          onClick={onClose}
          disabled={saving}
          aria-label="Close"
        >
          <X size={18} />
        </button>

        <div className="flex items-center justify-between pr-10 mb-4">
          <h3 className="m-0 text-lg font-bold text-dark">
            {mode === 'add' ? 'Add record' : 'Edit record'}
          </h3>
          <span className="text-sm font-semibold text-navy">
            {completedRequiredCount} / 7
          </span>
        </div>

        <form onSubmit={handleFormSubmit} noValidate>
          <div className="record-form-grid">
            <div>
              <label className="field-label">Date *</label>
              <input
                type="date"
                value={values.Date}
                disabled={saving}
                onChange={(e) => setField('Date', e.target.value)}
                className={errors.Date ? 'glass-input glass-input-error' : 'glass-input'}
              />
              {errors.Date && <div className="field-error">{errors.Date}</div>}
            </div>

            <div>
              <label className="field-label">Color name *</label>
              <input
                type="text"
                value={values['Color name']}
                disabled={saving}
                onChange={(e) => setField('Color name', e.target.value)}
                className={
                  errors['Color name'] ? 'glass-input glass-input-error' : 'glass-input'
                }
              />
              {errors['Color name'] && (
                <div className="field-error">{errors['Color name']}</div>
              )}
            </div>

            <ComboField
              label="Buyer"
              required
              value={values.Buyer}
              suggestions={getSuggestions('Buyer')}
              error={errors.Buyer}
              disabled={saving}
              onChange={(val) => setField('Buyer', val)}
            />

            <ComboField
              label="Customer"
              required
              value={values.Customer}
              suggestions={getSuggestions('Customer')}
              error={errors.Customer}
              disabled={saving}
              onChange={(val) => setField('Customer', val)}
            />

            <ComboField
              label="CTS"
              value={values.CTS}
              suggestions={getSuggestions('CTS')}
              disabled={saving}
              onChange={(val) => setField('CTS', val)}
            />

            <div>
              <label className="field-label">Quantity (pcs) *</label>
              <input
                type="number"
                min={0}
                value={values['Quantity (pcs)']}
                disabled={saving}
                onChange={(e) => setField('Quantity (pcs)', e.target.value)}
                className={
                  errors['Quantity (pcs)']
                    ? 'glass-input glass-input-error'
                    : 'glass-input'
                }
              />
              {errors['Quantity (pcs)'] && (
                <div className="field-error">{errors['Quantity (pcs)']}</div>
              )}
            </div>

            <div>
              <label className="field-label">Set samples</label>
              <input
                type="text"
                value={values['Set samples']}
                disabled={saving}
                onChange={(e) => setField('Set samples', e.target.value)}
                className="glass-input"
              />
            </div>

            <ComboField
              label="Tracking"
              required
              value={values.Tracking}
              suggestions={getSuggestions('Tracking')}
              error={errors.Tracking}
              disabled={saving}
              onChange={(val) => setField('Tracking', val)}
            />

            <ComboField
              label="Categories"
              required
              value={values.Categories}
              suggestions={getSuggestions('Categories')}
              error={errors.Categories}
              disabled={saving}
              onChange={(val) => setField('Categories', val)}
            />

            <ComboField
              label="Color Origin"
              value={values['Color Origin']}
              suggestions={getSuggestions('Color Origin')}
              disabled={saving}
              onChange={(val) => setField('Color Origin', val)}
            />

            <div className="form-field-full">
              <label className="field-label">Remark</label>
              <textarea
                rows={3}
                value={values.Remark}
                disabled={saving}
                onChange={(e) => setField('Remark', e.target.value)}
                className="glass-textarea"
              />
            </div>
          </div>

          {serverMessage && (
            <div className="field-error mt-3">{serverMessage}</div>
          )}

          <div className="sheet-actions flex items-center justify-end gap-2 mt-5">
            <button
              type="button"
              className="btn-glass"
              onClick={onClose}
              disabled={saving}
            >
              Cancel
            </button>
            <button type="submit" className="btn-primary" disabled={saving}>
              {saving ? 'Saving...' : 'Save'}
            </button>
          </div>
        </form>
      </div>
    </div>
  );
}
