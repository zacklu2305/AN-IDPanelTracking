import React, { useEffect, useMemo, useRef, useState } from 'react';
import { ChevronDown } from 'lucide-react';

interface MultiSelectFilterProps {
  label: string;
  options: string[];
  selected: string[];
  onChange: (next: string[]) => void;
}

export default function MultiSelectFilter({
  label,
  options,
  selected,
  onChange,
}: MultiSelectFilterProps) {
  const [open, setOpen] = useState(false);
  const [query, setQuery] = useState('');
  const wrapRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    if (!open) return;
    const handleOutside = (e: MouseEvent) => {
      if (wrapRef.current && !wrapRef.current.contains(e.target as Node)) {
        setOpen(false);
      }
    };
    document.addEventListener('mousedown', handleOutside);
    return () => document.removeEventListener('mousedown', handleOutside);
  }, [open]);

  const filteredOptions = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return options;
    return options.filter((opt) => opt.toLowerCase().includes(q));
  }, [options, query]);

  const toggleOption = (val: string) => {
    if (selected.includes(val)) {
      onChange(selected.filter((item) => item !== val));
    } else {
      onChange([...selected, val]);
    }
  };

  const buttonText =
    selected.length === 0
      ? `All ${label}`
      : selected.length === 1
      ? selected[0]
      : `${selected.length} selected`;

  return (
    <div className="filter-field" ref={wrapRef}>
      <span className="filter-label">{label}</span>
      <button
        type="button"
        className="glass-input flex items-center justify-between gap-2 text-left cursor-pointer"
        onClick={() => setOpen((prev) => !prev)}
      >
        <span className="truncate">{buttonText}</span>
        <ChevronDown size={16} className="shrink-0" />
      </button>

      {open && (
        <div className="multi-dropdown-menu">
          <input
            type="text"
            className="glass-input"
            placeholder={`Search ${label}...`}
            value={query}
            onChange={(e) => setQuery(e.target.value)}
            autoFocus
          />

          <div className="multi-dropdown-list">
            {filteredOptions.length === 0 ? (
              <div className="text-xs py-2 px-2 opacity-70">No matches</div>
            ) : (
              filteredOptions.map((opt) => {
                const checked = selected.includes(opt);
                return (
                  <label key={opt} className="multi-dropdown-option">
                    <input
                      type="checkbox"
                      checked={checked}
                      onChange={() => toggleOption(opt)}
                      className="w-4 h-4 accent-[#1F3A8A] shrink-0"
                    />
                    <span className="truncate" title={opt}>
                      {opt}
                    </span>
                  </label>
                );
              })
            )}
          </div>
        </div>
      )}
    </div>
  );
}
