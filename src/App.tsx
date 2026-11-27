import React, { useCallback, useEffect, useRef, useState } from 'react';
import {
  apiRequest,
  clearSavedSession,
  getSavedSession,
  saveSession,
} from './api';
import DashboardTab from './components/DashboardTab';
import LoginModal from './components/LoginModal';
import MasterDataTab from './components/MasterDataTab';
import type { RecordSaveResult } from './components/RecordFormModal';
import { LOGO_URL } from './config';
import type {
  AuthState,
  ColorRecord,
  DeleteRecordResponse,
  GetDataResponse,
  HelperLists,
  MutateRecordResponse,
  PingResponse,
  RecordPayload,
} from './types';
import {
  EMPTY_HELPERS,
  mergeRecordIntoHelpers,
  normalizeHelpers,
} from './utils/dataUtils';

type ActiveTab = 'dashboard' | 'master';

type PendingRetry = {
  run: (newSession: string) => void;
  cancel: () => void;
};

export default function App() {
  const [activeTab, setActiveTab] = useState<ActiveTab>('dashboard');
  const [records, setRecords] = useState<ColorRecord[]>([]);
  const [helpers, setHelpers] = useState<HelperLists>(EMPTY_HELPERS);
  const [initialLoading, setInitialLoading] = useState(true);
  const [refreshing, setRefreshing] = useState(false);
  const [errorMessage, setErrorMessage] = useState('');
  const [auth, setAuth] = useState<AuthState>({ session: null, email: null });
  const [loginOpen, setLoginOpen] = useState(false);
  const [highlightId, setHighlightId] = useState<string | null>(null);

  const pendingRetryRef = useRef<PendingRetry | null>(null);
  const highlightTimerRef = useRef<number | null>(null);

  const fetchData = useCallback(async (isInitial: boolean) => {
    if (isInitial) {
      setInitialLoading(true);
    } else {
      setRefreshing(true);
    }
    setErrorMessage('');
    try {
      const res = await apiRequest<GetDataResponse>('getData');
      if (res.status !== 'success') {
        setErrorMessage(res.message || 'Failed to load data.');
        return;
      }
      setRecords(Array.isArray(res.records) ? res.records : []);
      setHelpers(normalizeHelpers(res.helper));
    } catch {
      setErrorMessage('Connection problem. Please try again.');
    } finally {
      setInitialLoading(false);
      setRefreshing(false);
    }
  }, []);

  // Load data immediately on startup, and validate saved session in parallel without blocking data
  useEffect(() => {
    void fetchData(true);

    const saved = getSavedSession();
    if (!saved) return;

    void (async () => {
      try {
        const res = await apiRequest<PingResponse>('ping', { session: saved });
        if (res.status === 'success' && res.email) {
          setAuth({ session: saved, email: res.email });
        } else if (res.needLogin) {
          clearSavedSession();
          setAuth({ session: null, email: null });
        }
      } catch {
        // Keep logged out silently on ping failure
      }
    })();
  }, [fetchData]);

  useEffect(() => {
    return () => {
      if (highlightTimerRef.current !== null) {
        window.clearTimeout(highlightTimerRef.current);
      }
    };
  }, []);

  const triggerHighlight = useCallback((id: string) => {
    setHighlightId(id);
    if (highlightTimerRef.current !== null) {
      window.clearTimeout(highlightTimerRef.current);
    }
    highlightTimerRef.current = window.setTimeout(() => {
      setHighlightId(null);
    }, 3500);
  }, []);

  // Opens login modal and resolves with new session, or null if closed
  const promptLoginForRetry = useCallback((): Promise<string | null> => {
    clearSavedSession();
    setAuth({ session: null, email: null });
    setLoginOpen(true);

    return new Promise<string | null>((resolve) => {
      if (pendingRetryRef.current) {
        pendingRetryRef.current.cancel();
      }
      pendingRetryRef.current = {
        run: (newSession: string) => resolve(newSession),
        cancel: () => resolve(null),
      };
    });
  }, []);

  const handleLoginSuccess = useCallback((session: string, email: string) => {
    saveSession(session);
    setAuth({ session, email });
    setLoginOpen(false);
    if (pendingRetryRef.current) {
      const pending = pendingRetryRef.current;
      pendingRetryRef.current = null;
      pending.run(session);
    }
  }, []);

  const handleLoginClose = useCallback(() => {
    setLoginOpen(false);
    if (pendingRetryRef.current) {
      const pending = pendingRetryRef.current;
      pendingRetryRef.current = null;
      pending.cancel();
    }
  }, []);

  const handleLogout = useCallback(async () => {
    const currentSession = auth.session;
    clearSavedSession();
    setAuth({ session: null, email: null });

    if (currentSession) {
      try {
        await apiRequest('logout', { session: currentSession }, 3000);
      } catch {
        // Ignore logout network/timeout errors
      }
    }
  }, [auth.session]);

  const handleSaveRecord = useCallback(
    async (
      mode: 'add' | 'edit',
      payload: RecordPayload,
      id?: string
    ): Promise<RecordSaveResult> => {
      const execute = async (
        sessionToUse: string,
        allowRetry: boolean
      ): Promise<RecordSaveResult> => {
        try {
          const res =
            mode === 'add'
              ? await apiRequest<MutateRecordResponse>('add', {
                  session: sessionToUse,
                  record: payload,
                })
              : await apiRequest<MutateRecordResponse>('edit', {
                  session: sessionToUse,
                  id,
                  record: payload,
                });

          if (res.needLogin) {
            if (!allowRetry) {
              clearSavedSession();
              setAuth({ session: null, email: null });
              return { ok: false, message: res.message || 'Please sign in again.' };
            }
            const nextSession = await promptLoginForRetry();
            if (!nextSession) {
              return { ok: false, message: 'Sign in required.' };
            }
            return execute(nextSession, false);
          }

          if (res.status !== 'success') {
            return { ok: false, message: res.message || 'Failed to save record.' };
          }

          if (mode === 'edit' && res.unchanged) {
            return { ok: true, unchanged: true };
          }

          if (res.record) {
            const saved = res.record;
            if (mode === 'add') {
              setRecords((prev) => [saved, ...prev]);
              triggerHighlight(saved.ID);
            } else {
              setRecords((prev) =>
                prev.map((item) => (item.ID === saved.ID ? saved : item))
              );
            }
            setHelpers((prev) => mergeRecordIntoHelpers(prev, saved));
          }

          return { ok: true };
        } catch {
          return { ok: false, message: 'Connection problem. Please try again.' };
        }
      };

      let activeSession = auth.session;
      if (!activeSession) {
        activeSession = await promptLoginForRetry();
        if (!activeSession) {
          return { ok: false, message: 'Sign in required.' };
        }
        return execute(activeSession, false);
      }

      return execute(activeSession, true);
    },
    [auth.session, promptLoginForRetry, triggerHighlight]
  );

  const handleDeleteRecord = useCallback(
    async (record: ColorRecord): Promise<{ ok: boolean; message?: string }> => {
      const execute = async (
        sessionToUse: string,
        allowRetry: boolean
      ): Promise<{ ok: boolean; message?: string }> => {
        try {
          const res = await apiRequest<DeleteRecordResponse>('delete', {
            session: sessionToUse,
            id: record.ID,
          });

          if (res.needLogin) {
            if (!allowRetry) {
              clearSavedSession();
              setAuth({ session: null, email: null });
              return { ok: false, message: res.message || 'Please sign in again.' };
            }
            const nextSession = await promptLoginForRetry();
            if (!nextSession) {
              return { ok: false, message: 'Sign in required.' };
            }
            return execute(nextSession, false);
          }

          if (res.status !== 'success') {
            return { ok: false, message: res.message || 'Failed to delete record.' };
          }

          const deletedId = res.id || record.ID;
          setRecords((prev) => prev.filter((item) => item.ID !== deletedId));
          return { ok: true };
        } catch {
          return { ok: false, message: 'Connection problem. Please try again.' };
        }
      };

      let activeSession = auth.session;
      if (!activeSession) {
        activeSession = await promptLoginForRetry();
        if (!activeSession) {
          return { ok: false, message: 'Sign in required.' };
        }
        return execute(activeSession, false);
      }

      return execute(activeSession, true);
    },
    [auth.session, promptLoginForRetry]
  );

  const isLoggedIn = Boolean(auth.session && auth.email);

  return (
    <div className="app-shell">
      <div className="bg-blob-one" aria-hidden="true" />
      <div className="bg-blob-two" aria-hidden="true" />

      <header className="app-header">
        <div className="header-inner">
          <div className="header-brand">
            <div className="header-logo-pill">
              <img src={LOGO_URL} alt="AkzoNobel" className="header-logo-img" />
            </div>
            <h1 className="header-title">
              INDONESIA <span className="header-title-bold">COLOR</span> PANEL TRACKING MANAGEMENT
            </h1>
          </div>

          <nav className="header-nav" aria-label="Main navigation">
            <button
              type="button"
              onClick={() => setActiveTab('dashboard')}
              className={
                activeTab === 'dashboard' ? 'nav-tab nav-tab-active' : 'nav-tab'
              }
            >
              Dashboard
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('master')}
              className={activeTab === 'master' ? 'nav-tab nav-tab-active' : 'nav-tab'}
            >
              Master Data
            </button>
          </nav>

          <div className="header-auth-wrap">
            {isLoggedIn ? (
              <button
                type="button"
                className="header-auth-btn"
                onClick={() => void handleLogout()}
              >
                <span className="header-auth-email">{auth.email} | </span>
                <span>Log out</span>
              </button>
            ) : (
              <button
                type="button"
                className="btn-primary header-signin-btn"
                onClick={() => setLoginOpen(true)}
              >
                Sign in
              </button>
            )}
          </div>
        </div>
      </header>

      <main className="app-main">
        {errorMessage && (
          <div className="error-banner" role="alert">
            <span>{errorMessage}</span>
            <button
              type="button"
              className="btn-glass btn-dismiss"
              onClick={() => setErrorMessage('')}
            >
              Dismiss
            </button>
          </div>
        )}

        {activeTab === 'dashboard' ? (
          <DashboardTab
            records={records}
            loading={initialLoading}
            refreshing={refreshing}
            onRefresh={() => void fetchData(false)}
          />
        ) : (
          <MasterDataTab
            records={records}
            helpers={helpers}
            loading={initialLoading}
            refreshing={refreshing}
            isLoggedIn={isLoggedIn}
            highlightId={highlightId}
            onRefresh={() => void fetchData(false)}
            onSaveRecord={handleSaveRecord}
            onDeleteRecord={handleDeleteRecord}
          />
        )}
      </main>

      <footer className="app-footer">Developed by Zack Lu</footer>

      <LoginModal
        isOpen={loginOpen}
        onClose={handleLoginClose}
        onSuccess={handleLoginSuccess}
      />
    </div>
  );
}
