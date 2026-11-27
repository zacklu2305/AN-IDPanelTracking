import React, { useCallback, useEffect, useRef, useState } from 'react';
import { X } from 'lucide-react';
import { apiRequest } from '../api';
import { LOGO_URL } from '../config';
import type { RequestTokenResponse, VerifyTokenResponse } from '../types';

interface LoginModalProps {
  isOpen: boolean;
  onClose: () => void;
  onSuccess: (session: string, email: string) => void;
}

function formatErrorMessage(serverMessage?: string): string {
  const msg = String(serverMessage ?? '').trim();
  if (msg.toLowerCase().includes('not authorized')) {
    return 'This email is not authorized. Please contact the owner to get access.';
  }
  return msg || 'Connection problem. Please try again.';
}

function formatMMSS(totalSeconds: number): string {
  const clamped = Math.max(0, totalSeconds);
  const mins = Math.floor(clamped / 60);
  const secs = clamped % 60;
  return `${String(mins).padStart(2, '0')}:${String(secs).padStart(2, '0')}`;
}

export default function LoginModal({ isOpen, onClose, onSuccess }: LoginModalProps) {
  const [step, setStep] = useState<1 | 2>(1);
  const [email, setEmail] = useState('');
  const [code, setCode] = useState('');
  const [error, setError] = useState('');
  const [loading, setLoading] = useState(false);
  const [expiresLeft, setExpiresLeft] = useState(180);
  const [resendLeft, setResendLeft] = useState(30);
  const [otpFocused, setOtpFocused] = useState(false);

  const otpInputRef = useRef<HTMLInputElement | null>(null);
  const verifyingRef = useRef(false);

  // Reset state whenever modal opens
  useEffect(() => {
    if (isOpen) {
      setStep(1);
      setEmail('');
      setCode('');
      setError('');
      setLoading(false);
      setExpiresLeft(180);
      setResendLeft(30);
      verifyingRef.current = false;
    }
  }, [isOpen]);

  // Countdown timers on step 2
  useEffect(() => {
    if (!isOpen || step !== 2) return;
    const id = window.setInterval(() => {
      setExpiresLeft((prev) => (prev > 0 ? prev - 1 : 0));
      setResendLeft((prev) => (prev > 0 ? prev - 1 : 0));
    }, 1000);
    return () => window.clearInterval(id);
  }, [isOpen, step]);

  // Focus OTP input when entering step 2
  useEffect(() => {
    if (isOpen && step === 2) {
      window.setTimeout(() => {
        otpInputRef.current?.focus();
      }, 50);
    }
  }, [isOpen, step]);

  const sendCodeRequest = useCallback(async (targetEmail: string, isResend: boolean) => {
    const trimmed = targetEmail.trim();
    if (!trimmed) {
      setError('Please enter your email.');
      return;
    }
    setLoading(true);
    setError('');
    try {
      const res = await apiRequest<RequestTokenResponse>('requestToken', {
        email: trimmed,
      });
      if (res.status !== 'success') {
        setError(formatErrorMessage(res.message));
        return;
      }
      const exp =
        typeof res.expiresIn === 'number' && res.expiresIn > 0 ? res.expiresIn : 180;
      const resIn =
        typeof res.resendIn === 'number' && res.resendIn > 0 ? res.resendIn : 30;
      setExpiresLeft(exp);
      setResendLeft(resIn);
      setCode('');
      verifyingRef.current = false;
      setStep(2);
      if (isResend) {
        window.setTimeout(() => otpInputRef.current?.focus(), 40);
      }
    } catch {
      setError('Connection problem. Please try again.');
    } finally {
      setLoading(false);
    }
  }, []);

  const verifyCode = useCallback(
    async (digits: string) => {
      if (verifyingRef.current || expiresLeft <= 0) return;
      verifyingRef.current = true;
      setLoading(true);
      setError('');
      try {
        const res = await apiRequest<VerifyTokenResponse>('verifyToken', {
          email: email.trim(),
          token: digits,
        });
        if (res.status !== 'success' || !res.session) {
          setError(formatErrorMessage(res.message));
          setCode('');
          verifyingRef.current = false;
          window.setTimeout(() => otpInputRef.current?.focus(), 40);
          return;
        }
        onSuccess(res.session, res.email || email.trim());
      } catch {
        setError('Connection problem. Please try again.');
        verifyingRef.current = false;
      } finally {
        setLoading(false);
      }
    },
    [email, expiresLeft, onSuccess]
  );

  const handleOtpChange = (raw: string) => {
    if (expiresLeft <= 0 || loading) return;
    const digits = raw.replace(/\D/g, '').slice(0, 6);
    setCode(digits);
    setError('');
    if (digits.length === 6) {
      void verifyCode(digits);
    }
  };

  const handleOtpPaste = (e: React.ClipboardEvent<HTMLInputElement>) => {
    if (expiresLeft <= 0 || loading) return;
    e.preventDefault();
    const pasted = e.clipboardData.getData('text');
    handleOtpChange(pasted);
  };

  const handleStep1Submit = (e: React.FormEvent) => {
    e.preventDefault();
    void sendCodeRequest(email, false);
  };

  const handleUseDifferentEmail = () => {
    setStep(1);
    setCode('');
    setError('');
    verifyingRef.current = false;
  };

  if (!isOpen) return null;

  const isExpired = expiresLeft <= 0;
  const isUrgent = expiresLeft > 0 && expiresLeft <= 30;

  return (
    <div className="modal-backdrop" role="dialog" aria-modal="true" aria-label="Sign in">
      <div className="glass-card login-card">
        <button
          type="button"
          className="modal-close-btn"
          onClick={onClose}
          aria-label="Close"
        >
          <X size={18} />
        </button>

        <div className="flex flex-col items-center text-center">
          <img src={LOGO_URL} alt="AkzoNobel" className="login-logo" />
          <h2 className="m-0 text-xl font-bold text-dark">Sign in</h2>
          <p className="mt-1 mb-5 text-sm text-muted">
            Enter your authorized email
          </p>
        </div>

        {step === 1 ? (
          <form onSubmit={handleStep1Submit} autoComplete="off">
            <div className="mb-3">
              <input
                type="email"
                name="cpt-login-id-x1"
                inputMode="email"
                autoComplete="off"
                autoCapitalize="none"
                autoCorrect="off"
                spellCheck={false}
                placeholder="name@company.com"
                value={email}
                onChange={(e) => {
                  setEmail(e.target.value);
                  if (error) setError('');
                }}
                disabled={loading}
                className={error ? 'glass-input glass-input-error' : 'glass-input'}
              />
              {error && <div className="field-error">{error}</div>}
            </div>

            <button
              type="submit"
              disabled={loading}
              className="btn-primary w-full"
            >
              {loading ? 'Sending...' : 'Send code'}
            </button>
          </form>
        ) : (
          <div>
            <p className="text-sm text-center mb-2 text-dark">
              Enter the 6-digit code sent to <strong>{email.trim()}</strong>
            </p>

            <div
              className="otp-container"
              onClick={() => {
                if (!isExpired && !loading) otpInputRef.current?.focus();
              }}
            >
              <input
                ref={otpInputRef}
                type="text"
                inputMode="numeric"
                autoComplete="one-time-code"
                maxLength={6}
                value={code}
                disabled={isExpired || loading}
                onFocus={() => setOtpFocused(true)}
                onBlur={() => setOtpFocused(false)}
                onChange={(e) => handleOtpChange(e.target.value)}
                onPaste={handleOtpPaste}
                className="otp-hidden-input"
                aria-label="6-digit verification code"
              />
              {[0, 1, 2, 3, 4, 5].map((idx) => {
                const char = code[idx] || '';
                const isActive =
                  otpFocused &&
                  !isExpired &&
                  (idx === code.length || (code.length === 6 && idx === 5));
                const boxClass = isExpired
                  ? 'otp-box otp-box-disabled'
                  : isActive
                  ? 'otp-box otp-box-active'
                  : 'otp-box';
                return (
                  <div key={idx} className={boxClass}>
                    {char}
                  </div>
                );
              })}
            </div>

            {error && <div className="field-error text-center mb-2">{error}</div>}

            <div
              className={
                isExpired || isUrgent
                  ? 'text-center text-sm font-medium mb-4 text-urgent'
                  : 'text-center text-sm font-medium mb-4 text-dark'
              }
            >
              {isExpired
                ? 'Code expired. Request a new code.'
                : `Code expires in ${formatMMSS(expiresLeft)}`}
            </div>

            <button
              type="button"
              disabled={resendLeft > 0 || loading}
              onClick={() => void sendCodeRequest(email, true)}
              className="btn-glass w-full mb-3"
            >
              {resendLeft > 0 ? `Resend in ${resendLeft}s` : 'Resend code'}
            </button>

            <div className="text-center">
              <button
                type="button"
                className="link-btn"
                onClick={handleUseDifferentEmail}
                disabled={loading}
              >
                Use a different email
              </button>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}
