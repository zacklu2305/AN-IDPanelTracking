import { REMEMBER_SESSION, SCRIPT_URL, SESSION_STORAGE_KEY } from './config';
import type { ApiBaseResponse } from './types';

let memorySession: string | null = null;

export function getSavedSession(): string | null {
  if (REMEMBER_SESSION) {
    try {
      const fromLocal = window.localStorage.getItem(SESSION_STORAGE_KEY);
      if (fromLocal) {
        memorySession = fromLocal;
        return fromLocal;
      }
    } catch {
      // Fallback silently to sessionStorage / memory
    }
  }
  try {
    const fromSession = window.sessionStorage.getItem(SESSION_STORAGE_KEY);
    if (fromSession) {
      memorySession = fromSession;
      return fromSession;
    }
  } catch {
    // Fallback silently to memory
  }
  return memorySession;
}

export function saveSession(session: string): void {
  memorySession = session;
  if (REMEMBER_SESSION) {
    try {
      window.localStorage.setItem(SESSION_STORAGE_KEY, session);
      return;
    } catch {
      // Fallback to sessionStorage
    }
  } else {
    try {
      window.localStorage.removeItem(SESSION_STORAGE_KEY);
    } catch {
      // Ignore storage error
    }
  }
  try {
    window.sessionStorage.setItem(SESSION_STORAGE_KEY, session);
  } catch {
    // Kept in memory only
  }
}

export function clearSavedSession(): void {
  memorySession = null;
  try {
    window.localStorage.removeItem(SESSION_STORAGE_KEY);
  } catch {
    // Ignore storage error
  }
  try {
    window.sessionStorage.removeItem(SESSION_STORAGE_KEY);
  } catch {
    // Ignore storage error
  }
}

export async function apiRequest<T extends ApiBaseResponse>(
  action: string,
  payload: Record<string, unknown> = {},
  timeoutMs?: number
): Promise<T> {
  const controller = timeoutMs ? new AbortController() : null;
  const timer =
    controller && timeoutMs
      ? window.setTimeout(() => controller.abort(), timeoutMs)
      : null;

  try {
    const response = await fetch(SCRIPT_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({ action, ...payload }),
      signal: controller ? controller.signal : undefined,
    });
    const text = await response.text();
    const json = JSON.parse(text) as T;
    return json;
  } finally {
    if (timer !== null) {
      window.clearTimeout(timer);
    }
  }
}
