import React, { useEffect, useRef } from 'react';

export interface ToastData {
  id: number;
  message: string;
  variant: 'undo' | 'plain' | 'error';
  binIds?: string[];
  durationSeconds: number;
}

interface ToastBarProps {
  toast: ToastData | null;
  undoing: boolean;
  onUndo: () => void;
}

export default function ToastBar({ toast, undoing, onUndo }: ToastBarProps) {
  const progressRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    if (!toast || toast.variant !== 'undo' || undoing) return;
    const el = progressRef.current;
    if (el) {
      el.style.animationDuration = `${toast.durationSeconds}s`;
    }
  }, [toast, undoing]);

  if (!toast) return null;

  const isUndo = toast.variant === 'undo';
  const isError = toast.variant === 'error';

  return (
    <div
      key={toast.id}
      className={isError ? 'app-toast app-toast-error' : 'app-toast'}
      role={isError ? 'alert' : 'status'}
      aria-live="polite"
    >
      <div className="app-toast-content">
        <span className="app-toast-text">
          {undoing ? 'Undoing...' : toast.message}
        </span>

        {isUndo && !undoing && (
          <button
            type="button"
            className="app-toast-undo-btn"
            onClick={onUndo}
          >
            Undo
          </button>
        )}
      </div>

      {isUndo && !undoing && (
        <div
          ref={progressRef}
          className="app-toast-progress"
          aria-hidden="true"
        />
      )}
    </div>
  );
}
