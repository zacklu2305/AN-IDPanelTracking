// Author: Zack Lu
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
import RecycleBinTab from './components/RecycleBinTab';
import ToastBar, { type ToastData } from './components/ToastBar';
import {
  ENABLE_RECYCLE_BIN,
  ENABLE_UNDO_TOAST,
  LOGO_URL,
  UNDO_SECONDS,
} from './config';
import type {
  AddBatchResponse,
  AuthState,
  BinDeleteResponse,
  BinItem,
  ColorRecord,
  DeleteManyResponse,
  DeleteRecordResponse,
  GetBinResponse,
  GetDataResponse,
  HelperLists,
  MutateRecordResponse,
  PingResponse,
  RecordPayload,
  RestoreResponse,
  UploadRecordPayload,
} from './types';
import {
  EMPTY_HELPERS,
  mergeRecordIntoHelpers,
  normalizeHelpers,
} from './utils/dataUtils';

type ActiveTab = 'dashboard' | 'master' | 'bin';

interface NavTabsProps {
  activeTab: ActiveTab;
  showRecycleBinTab: boolean;
  onSelectTab: (tab: ActiveTab) => void;
}

function NavTabs({ activeTab, showRecycleBinTab, onSelectTab }: NavTabsProps) {
  return (
    <nav
      className={showRecycleBinTab ? 'header-nav header-nav-three' : 'header-nav'}
      aria-label="Main navigation"
    >
      <button
        type="button"
        onClick={() => onSelectTab('dashboard')}
        className={activeTab === 'dashboard' ? 'nav-tab nav-tab-active' : 'nav-tab'}
      >
        Dashboard
      </button>
      <button
        type="button"
        onClick={() => onSelectTab('master')}
        className={activeTab === 'master' ? 'nav-tab nav-tab-active' : 'nav-tab'}
      >
        Master Data
      </button>
      {showRecycleBinTab && (
        <button
          type="button"
          onClick={() => onSelectTab('bin')}
          className={activeTab === 'bin' ? 'nav-tab nav-tab-active' : 'nav-tab'}
        >
          Recycle Bin
        </button>
      )}
    </nav>
  );
}

type PendingRetry = {
  run: (newSession: string) => void;
  cancel: () => void;
};

export default function App() {
  const [activeTab, setActiveTab] = useState<ActiveTab>('dashboard');
  const [isMobile, setIsMobile] = useState<boolean>(() =>
    typeof window !== 'undefined'
      ? window.matchMedia('(max-width: 767px)').matches
      : false
  );
  const [records, setRecords] = useState<ColorRecord[]>([]);
  const [helpers, setHelpers] = useState<HelperLists>(EMPTY_HELPERS);
  const [initialLoading, setInitialLoading] = useState(true);
  const [refreshing, setRefreshing] = useState(false);
  const [errorMessage, setErrorMessage] = useState('');
  const [auth, setAuth] = useState<AuthState>({ session: null, email: null });
  const [loginOpen, setLoginOpen] = useState(false);
  const [highlightId, setHighlightId] = useState<string | null>(null);

  const [binItems, setBinItems] = useState<BinItem[]>([]);
  const [binRetentionDays, setBinRetentionDays] = useState<number>(90);
  const [binLoading, setBinLoading] = useState(false);
  const [binRefreshing, setBinRefreshing] = useState(false);
  const [binError, setBinError] = useState('');

  const [toast, setToast] = useState<ToastData | null>(null);
  const [undoing, setUndoing] = useState(false);

  const pendingRetryRef = useRef<PendingRetry | null>(null);
  const highlightTimerRef = useRef<number | null>(null);
  const toastTimerRef = useRef<number | null>(null);
  const toastIdRef = useRef(0);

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
      if (toastTimerRef.current !== null) {
        window.clearTimeout(toastTimerRef.current);
      }
    };
  }, []);

  const clearBinState = useCallback(() => {
    setBinItems([]);
    setBinRetentionDays(90);
    setBinLoading(false);
    setBinRefreshing(false);
    setBinError('');
  }, []);

  const showToast = useCallback(
    (
      message: string,
      variant: 'undo' | 'plain' | 'error',
      durationSeconds: number,
      binIds?: string[]
    ) => {
      if (toastTimerRef.current !== null) {
        window.clearTimeout(toastTimerRef.current);
        toastTimerRef.current = null;
      }
      toastIdRef.current += 1;
      const nextId = toastIdRef.current;
      setUndoing(false);
      setToast({
        id: nextId,
        message,
        variant,
        binIds,
        durationSeconds,
      });
      toastTimerRef.current = window.setTimeout(() => {
        setToast((current) => (current && current.id === nextId ? null : current));
        toastTimerRef.current = null;
      }, durationSeconds * 1000);
    },
    []
  );

  const showUndoToast = useCallback(
    (message: string, binIds?: string[]) => {
      if (!ENABLE_UNDO_TOAST) return;
      if (!Array.isArray(binIds) || binIds.length === 0) return;
      showToast(message, 'undo', UNDO_SECONDS, binIds);
    },
    [showToast]
  );

  const showPlainToast = useCallback(
    (message: string, durationSeconds = 3) => {
      showToast(message, 'plain', durationSeconds);
    },
    [showToast]
  );

  const showErrorToast = useCallback(
    (message: string, durationSeconds = 6) => {
      showToast(message, 'error', durationSeconds);
    },
    [showToast]
  );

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
    clearBinState();
    setActiveTab((prev) => (prev === 'bin' ? 'dashboard' : prev));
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
  }, [clearBinState]);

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
    clearBinState();
    setActiveTab((prev) => (prev === 'bin' ? 'dashboard' : prev));
    if (toastTimerRef.current !== null) {
      window.clearTimeout(toastTimerRef.current);
      toastTimerRef.current = null;
    }
    setToast(null);
    setUndoing(false);

    if (currentSession) {
      try {
        await apiRequest('logout', { session: currentSession }, 3000);
      } catch {
        // Ignore logout network/timeout errors
      }
    }
  }, [auth.session, clearBinState]);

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
              showUndoToast('Record saved', res.binIds);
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
    [auth.session, promptLoginForRetry, showUndoToast, triggerHighlight]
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
          showUndoToast('Record deleted', res.binIds);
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
    [auth.session, promptLoginForRetry, showUndoToast]
  );

  const handleDeleteMany = useCallback(
    async (ids: string[]): Promise<{ ok: boolean; message?: string }> => {
      const execute = async (
        sessionToUse: string,
        allowRetry: boolean
      ): Promise<{ ok: boolean; message?: string }> => {
        try {
          const res = await apiRequest<DeleteManyResponse>('deleteMany', {
            session: sessionToUse,
            ids,
          });

          if (res.needLogin) {
            if (!allowRetry) {
              clearSavedSession();
              setAuth({ session: null, email: null });
              clearBinState();
              return { ok: false, message: res.message || 'Please sign in again.' };
            }
            const nextSession = await promptLoginForRetry();
            if (!nextSession) {
              return { ok: false, message: 'Sign in required.' };
            }
            return execute(nextSession, false);
          }

          if (res.status !== 'success') {
            return { ok: false, message: res.message || 'Failed to delete records.' };
          }

          const deletedCount =
            Array.isArray(res.deleted) && res.deleted.length > 0
              ? res.deleted.length
              : ids.length;
          await fetchData(false);
          showUndoToast(`${deletedCount} records deleted`, res.binIds);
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
    [auth.session, clearBinState, fetchData, promptLoginForRetry, showUndoToast]
  );

  const fetchBin = useCallback(
    async (isRefresh: boolean, sessionOverride?: string) => {
      if (!ENABLE_RECYCLE_BIN) return;
      const sessionToUse = sessionOverride ?? auth.session;
      if (!sessionToUse) return;

      if (isRefresh) {
        setBinRefreshing(true);
      } else {
        setBinLoading(true);
      }
      setBinError('');

      try {
        const res = await apiRequest<GetBinResponse>('getBin', {
          session: sessionToUse,
        });

        if (res.needLogin) {
          void promptLoginForRetry();
          return;
        }

        if (res.status !== 'success') {
          setBinError(res.message || 'Failed to load Recycle Bin.');
          return;
        }

        setBinItems(Array.isArray(res.items) ? res.items : []);
        if (typeof res.retentionDays === 'number' && res.retentionDays > 0) {
          setBinRetentionDays(res.retentionDays);
        }
      } catch {
        setBinError('Connection problem. Please try again.');
      } finally {
        setBinLoading(false);
        setBinRefreshing(false);
      }
    },
    [auth.session, promptLoginForRetry]
  );

  const handleRestoreBin = useCallback(
    async (binIds: string[]): Promise<{ ok: boolean; message?: string }> => {
      const execute = async (
        sessionToUse: string,
        allowRetry: boolean
      ): Promise<{ ok: boolean; message?: string }> => {
        try {
          const res = await apiRequest<RestoreResponse>('restore', {
            session: sessionToUse,
            binIds,
          });

          if (res.needLogin) {
            if (!allowRetry) {
              clearSavedSession();
              setAuth({ session: null, email: null });
              clearBinState();
              setActiveTab((prev) => (prev === 'bin' ? 'dashboard' : prev));
              return { ok: false, message: res.message || 'Please sign in again.' };
            }
            const nextSession = await promptLoginForRetry();
            if (!nextSession) {
              return { ok: false, message: 'Sign in required.' };
            }
            return execute(nextSession, false);
          }

          if (res.status !== 'success') {
            return { ok: false, message: res.message || 'Failed to restore items.' };
          }

          const restoredCount =
            (Array.isArray(res.restored) ? res.restored.length : 0) +
              (Array.isArray(res.replaced) ? res.replaced.length : 0) ||
            binIds.length;

          await Promise.all([fetchBin(true, sessionToUse), fetchData(false)]);
          showPlainToast(`${restoredCount} records restored`, 3);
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
    [auth.session, clearBinState, fetchBin, fetchData, promptLoginForRetry, showPlainToast]
  );

  const handleBinDelete = useCallback(
    async (binIds: string[]): Promise<{ ok: boolean; message?: string }> => {
      const execute = async (
        sessionToUse: string,
        allowRetry: boolean
      ): Promise<{ ok: boolean; message?: string }> => {
        try {
          const res = await apiRequest<BinDeleteResponse>('binDelete', {
            session: sessionToUse,
            binIds,
          });

          if (res.needLogin) {
            if (!allowRetry) {
              clearSavedSession();
              setAuth({ session: null, email: null });
              clearBinState();
              setActiveTab((prev) => (prev === 'bin' ? 'dashboard' : prev));
              return { ok: false, message: res.message || 'Please sign in again.' };
            }
            const nextSession = await promptLoginForRetry();
            if (!nextSession) {
              return { ok: false, message: 'Sign in required.' };
            }
            return execute(nextSession, false);
          }

          if (res.status !== 'success') {
            return { ok: false, message: res.message || 'Failed to delete items.' };
          }

          const deletedCount =
            Array.isArray(res.deleted) && res.deleted.length > 0
              ? res.deleted.length
              : binIds.length;
          await fetchBin(true, sessionToUse);
          showPlainToast(`${deletedCount} items deleted forever`, 3);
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
    [auth.session, clearBinState, fetchBin, promptLoginForRetry, showPlainToast]
  );

  const handleUndo = useCallback(async () => {
    if (!toast || toast.variant !== 'undo' || !toast.binIds?.length || undoing) {
      return;
    }
    const binIdsToRestore = toast.binIds;
    if (toastTimerRef.current !== null) {
      window.clearTimeout(toastTimerRef.current);
      toastTimerRef.current = null;
    }
    setUndoing(true);

    const execute = async (
      sessionToUse: string,
      allowRetry: boolean
    ): Promise<void> => {
      try {
        const res = await apiRequest<RestoreResponse>('restore', {
          session: sessionToUse,
          binIds: binIdsToRestore,
        });

        if (res.needLogin) {
          if (!allowRetry) {
            clearSavedSession();
            setAuth({ session: null, email: null });
            clearBinState();
            showErrorToast(
              `Could not undo: ${res.message || 'Please sign in again.'}`,
              6
            );
            return;
          }
          const nextSession = await promptLoginForRetry();
          if (!nextSession) {
            showErrorToast('Could not undo: Sign in required.', 6);
            return;
          }
          await execute(nextSession, false);
          return;
        }

        if (res.status !== 'success') {
          showErrorToast(
            `Could not undo: ${res.message || 'Unknown error.'}`,
            6
          );
          return;
        }

        await fetchData(false);
        showPlainToast('Undone', 3);
      } catch {
        showErrorToast(
          'Could not undo: Connection problem. Please try again.',
          6
        );
      } finally {
        setUndoing(false);
      }
    };

    let activeSession = auth.session;
    if (!activeSession) {
      activeSession = await promptLoginForRetry();
      if (!activeSession) {
        setUndoing(false);
        showErrorToast('Could not undo: Sign in required.', 6);
        return;
      }
      await execute(activeSession, false);
      return;
    }

    await execute(activeSession, true);
  }, [
    auth.session,
    clearBinState,
    fetchData,
    promptLoginForRetry,
    showErrorToast,
    showPlainToast,
    toast,
    undoing,
  ]);

  const handleAddBatch = useCallback(
    async (
      fileName: string,
      batchRecords: UploadRecordPayload[]
    ): Promise<{ ok: boolean; message?: string }> => {
      const execute = async (
        sessionToUse: string,
        allowRetry: boolean
      ): Promise<{ ok: boolean; message?: string }> => {
        try {
          const res = await apiRequest<AddBatchResponse>('addBatch', {
            session: sessionToUse,
            fileName,
            records: batchRecords,
          });

          if (res.needLogin) {
            if (!allowRetry) {
              clearSavedSession();
              setAuth({ session: null, email: null });
              clearBinState();
              return { ok: false, message: res.message || 'Please sign in again.' };
            }
            const nextSession = await promptLoginForRetry();
            if (!nextSession) {
              return { ok: false, message: 'Sign in required.' };
            }
            return execute(nextSession, false);
          }

          if (res.status !== 'success') {
            return { ok: false, message: res.message || 'Failed to import records.' };
          }

          const count =
            typeof res.count === 'number' && res.count > 0
              ? res.count
              : batchRecords.length;
          await fetchData(false);
          const idRange =
            res.firstId && res.lastId ? ` (${res.firstId} to ${res.lastId})` : '';
          showPlainToast(`Imported ${count} records${idRange}`, 6);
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
    [auth.session, clearBinState, fetchData, promptLoginForRetry, showPlainToast]
  );

  const isLoggedIn = Boolean(auth.session && auth.email);
  const showRecycleBinTab = ENABLE_RECYCLE_BIN && isLoggedIn;

  // Keep mobile breakpoint state synced on resize
  useEffect(() => {
    const mq = window.matchMedia('(max-width: 767px)');
    const onChange = (e: MediaQueryListEvent) => setIsMobile(e.matches);
    setIsMobile(mq.matches);
    if (typeof mq.addEventListener === 'function') {
      mq.addEventListener('change', onChange);
      return () => mq.removeEventListener('change', onChange);
    }
    mq.addListener(onChange);
    return () => mq.removeListener(onChange);
  }, []);

  // Redirect away from Recycle Bin if logged out, and load bin whenever opened while logged in
  useEffect(() => {
    if (!showRecycleBinTab) {
      if (activeTab === 'bin') {
        setActiveTab('dashboard');
      }
      return;
    }
    if (activeTab === 'bin') {
      void fetchBin(false);
    }
  }, [activeTab, fetchBin, showRecycleBinTab]);

  const navTabsNode = (
    <NavTabs
      activeTab={activeTab}
      showRecycleBinTab={showRecycleBinTab}
      onSelectTab={setActiveTab}
    />
  );

  return (
    <div className="app-shell">
      <div className="liquid-bg-canvas" aria-hidden="true">
        <div className="liquid-blob-navy" />
        <div className="liquid-blob-cobalt" />
        <div className="liquid-blob-sky" />
      </div>

      <div className="app-foreground">
        <header className="app-header">
          <div className="header-inner">
            <div className="header-brand">
              <div className="header-logo-pill">
                <img src={LOGO_URL} alt="AkzoNobel" className="header-logo-img" />
              </div>
              <h1 className="header-title">
                INDONESIA COLOR PANEL TRACKING MANAGEMENT
              </h1>
            </div>

            {isMobile && navTabsNode}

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

          {!isMobile && activeTab !== 'dashboard' && (
            <div className="dash-toolbar dash-toolbar-desktop">
              <div className="dash-toolbar-left" />
              <div className="dash-toolbar-center">{navTabsNode}</div>
              <div className="dash-toolbar-right" />
            </div>
          )}

          {activeTab === 'dashboard' ? (
            <DashboardTab
              records={records}
              loading={initialLoading}
              refreshing={refreshing}
              onRefresh={() => void fetchData(false)}
              desktopNav={!isMobile ? navTabsNode : null}
            />
          ) : activeTab === 'bin' && showRecycleBinTab ? (
            <RecycleBinTab
              items={binItems}
              retentionDays={binRetentionDays}
              loading={binLoading}
              refreshing={binRefreshing}
              loadError={binError}
              onRefresh={() => void fetchBin(true)}
              onRestore={handleRestoreBin}
              onDeleteForever={handleBinDelete}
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
              onBulkDelete={handleDeleteMany}
              onUploadBatch={handleAddBatch}
            />
          )}
        </main>

        <footer className="app-footer">Developed by Zack Lu</footer>
      </div>

      <ToastBar toast={toast} undoing={undoing} onUndo={() => void handleUndo()} />

      <LoginModal
        isOpen={loginOpen}
        onClose={handleLoginClose}
        onSuccess={handleLoginSuccess}
      />
    </div>
  );
}
