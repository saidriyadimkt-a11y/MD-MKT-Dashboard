import React, { createContext, useCallback, useContext, useEffect, useRef, useState } from 'react';
import { AppUserAccount } from '../types/retail';
import {
  apiFetch,
  setAuthToken,
  setDbConnectionStatus,
} from '../lib/apiClient';

interface AuthContextValue {
  user: AppUserAccount | null;
  authReady: boolean;
  dbConnected: boolean;
  dbWarning: string | null;
  signingIn: boolean;
  authError: string | null;
  idleLogoutNotice: boolean;
  clearIdleLogoutNotice: () => void;
  loginLocal: (
    identifier: string,
    password: string,
    rememberMe?: boolean
  ) => Promise<{ ok: boolean; user?: AppUserAccount; error?: string }>;
  logoutLocal: () => Promise<void>;
  refreshSession: () => Promise<void>;
}

const AuthContext = createContext<AuthContextValue | null>(null);

const IDLE_TIMEOUT_MS = 60 * 60 * 1000; // 1 hour without activity -> auto logout
const LAST_ACTIVITY_STORAGE_KEY = 'mdmkt_last_activity_at_v1';
const IDLE_LOGOUT_BROADCAST_KEY = 'mdmkt_idle_logout_at_v1';
const ACTIVITY_WRITE_THROTTLE_MS = 10_000;

function readLastActivityAt(): number | null {
  if (typeof window === 'undefined') return null;
  try {
    const raw = window.localStorage.getItem(LAST_ACTIVITY_STORAGE_KEY);
    if (!raw) return null;
    const num = Number(raw);
    return Number.isFinite(num) && num > 0 ? num : null;
  } catch {
    return null;
  }
}

function writeLastActivityAt(ts: number): void {
  if (typeof window === 'undefined') return;
  try {
    window.localStorage.setItem(LAST_ACTIVITY_STORAGE_KEY, String(ts));
  } catch {
    // Ignore storage quota / private mode errors
  }
}

function clearLastActivityAt(): void {
  if (typeof window === 'undefined') return;
  try {
    window.localStorage.removeItem(LAST_ACTIVITY_STORAGE_KEY);
  } catch {
    // Ignore storage errors
  }
}

interface HealthResponse {
  ok: boolean;
  dbConnected: boolean;
  mode: 'postgres' | 'local-disk' | 'fallback';
  warning?: string;
}

interface AuthResponse {
  ok?: boolean;
  token?: string;
  user?: AppUserAccount;
  dbConnected?: boolean;
  error?: string;
}

const isTransientStatus = (status: number): boolean => status === 0 || status >= 500;

export const AuthProvider: React.FC<{ children: React.ReactNode }> = ({ children }) => {
  const [user, setUser] = useState<AppUserAccount | null>(null);
  const [authReady, setAuthReady] = useState(false);
  const [dbConnected, setDbConnected] = useState(false);
  const [dbWarning, setDbWarning] = useState<string | null>(null);
  const [signingIn, setSigningIn] = useState(false);
  const [authError, setAuthError] = useState<string | null>(null);
  const [idleLogoutNotice, setIdleLogoutNotice] = useState(false);

  const userRef = useRef<AppUserAccount | null>(null);
  userRef.current = user;
  const idleLogoutNoticeRef = useRef(false);
  idleLogoutNoticeRef.current = idleLogoutNotice;
  const dbConnectedRef = useRef(false);
  dbConnectedRef.current = dbConnected;
  const lastTransientFailureRef = useRef(false);
  const syncInFlightRef = useRef(false);
  const idleLogoutInFlightRef = useRef(false);
  const lastActivityRef = useRef<number>(readLastActivityAt() ?? Date.now());

  const clearIdleLogoutNotice = useCallback(() => {
    setIdleLogoutNotice(false);
  }, []);

  const performIdleLogout = useCallback(async (broadcast = true) => {
    if (idleLogoutInFlightRef.current) return;
    idleLogoutInFlightRef.current = true;
    try {
      // Mark stored activity as expired (1) so a reload or offline-to-online wake can never silently revive the session
      writeLastActivityAt(1);
      lastActivityRef.current = 1;
      if (broadcast && typeof window !== 'undefined') {
        try {
          window.localStorage.setItem(IDLE_LOGOUT_BROADCAST_KEY, String(Date.now()));
        } catch {
          // Ignore storage errors
        }
      }
      setAuthToken(null);
      setUser(null);
      setIdleLogoutNotice(true);
      await apiFetch('/api/auth/logout', { method: 'POST', silent: true });
    } catch {
      // Ignore network errors on idle logout
    } finally {
      idleLogoutInFlightRef.current = false;
    }
  }, []);

  const syncHealthAndSession = useCallback(async () => {
    if (syncInFlightRef.current) return;
    syncInFlightRef.current = true;
    try {
      let healthRes = await apiFetch<HealthResponse>('/api/health');
      if (!healthRes.ok && isTransientStatus(healthRes.status)) {
        await new Promise((r) => window.setTimeout(r, 600));
        healthRes = await apiFetch<HealthResponse>('/api/health');
      }

      if (healthRes.ok && healthRes.data) {
        const connected = Boolean(healthRes.data.dbConnected);
        const warning = healthRes.data.warning || null;
        setDbConnected(connected);
        setDbWarning(warning);
        setDbConnectionStatus(connected, warning);
        if (!connected) {
          console.warn(
            '[PostgreSQL Fallback]',
            warning ||
              'Koneksi PostgreSQL lokal belum tersedia. Aplikasi berjalan dalam mode preview/fallback lokal.'
          );
        }
      } else if (!dbConnectedRef.current || !isTransientStatus(healthRes.status)) {
        setDbConnected(false);
        const msg =
          'Backend server atau PostgreSQL lokal belum terjangkau. Menggunakan fallback penyimpanan lokal.';
        setDbWarning(msg);
        setDbConnectionStatus(false, msg);
        console.warn('[PostgreSQL Fallback]', msg);
        lastTransientFailureRef.current = isTransientStatus(healthRes.status);
      } else {
        // Keep existing connection state intact on transient wake-up network blip
        lastTransientFailureRef.current = true;
      }

      let meRes = await apiFetch<AuthResponse>('/api/auth/me');
      if (!meRes.ok && isTransientStatus(meRes.status)) {
        await new Promise((r) => window.setTimeout(r, 600));
        meRes = await apiFetch<AuthResponse>('/api/auth/me');
      }

      if (meRes.ok && meRes.data?.user) {
        const storedLastActivity = readLastActivityAt();
        if (storedLastActivity !== null && Date.now() - storedLastActivity >= IDLE_TIMEOUT_MS) {
          lastTransientFailureRef.current = false;
          await performIdleLogout(true);
          return;
        }
        const now = Date.now();
        lastActivityRef.current = now;
        writeLastActivityAt(now);
        if (meRes.data.token) {
          setAuthToken(meRes.data.token);
        }
        if (typeof meRes.data.dbConnected === 'boolean') {
          setDbConnected(meRes.data.dbConnected);
          setDbConnectionStatus(meRes.data.dbConnected);
        }
        lastTransientFailureRef.current = false;
        setUser(meRes.data.user);
      } else if (meRes.status === 401 || meRes.status === 403) {
        // Only clear session on explicit server auth rejection, never on sleep/network glitches
        lastTransientFailureRef.current = false;
        setAuthToken(null);
        setUser(null);
      } else {
        lastTransientFailureRef.current = true;
      }
    } finally {
      syncInFlightRef.current = false;
    }
  }, [performIdleLogout]);

  useEffect(() => {
    let cancelled = false;
    (async () => {
      await syncHealthAndSession();
      if (!cancelled) {
        setAuthReady(true);
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [syncHealthAndSession]);

  // Silently recover connection & session after laptop wakes from sleep or regains network
  useEffect(() => {
    let wakeTimer: number | null = null;
    const scheduleWakeSync = () => {
      if (wakeTimer) window.clearTimeout(wakeTimer);
      wakeTimer = window.setTimeout(() => {
        wakeTimer = null;
        if (idleLogoutNoticeRef.current) return;
        if (!dbConnectedRef.current || lastTransientFailureRef.current || !userRef.current) {
          void syncHealthAndSession();
        }
      }, 600);
    };

    const handleVisibilityChange = () => {
      if (document.visibilityState === 'visible') {
        scheduleWakeSync();
      }
    };
    const handleOnline = () => {
      scheduleWakeSync();
    };

    document.addEventListener('visibilitychange', handleVisibilityChange);
    window.addEventListener('online', handleOnline);
    return () => {
      if (wakeTimer) window.clearTimeout(wakeTimer);
      document.removeEventListener('visibilitychange', handleVisibilityChange);
      window.removeEventListener('online', handleOnline);
    };
  }, [syncHealthAndSession]);

  // Auto-logout after 1 hour of user inactivity (supports multi-tab sync & browser sleep/wake)
  useEffect(() => {
    if (!user) return;

    let idleTimer: number | null = null;
    let lastPersistedWrite = 0;

    const getLatestActivityTs = (): number => {
      const stored = readLastActivityAt();
      return stored !== null ? Math.max(lastActivityRef.current, stored) : lastActivityRef.current;
    };

    const scheduleIdleCheck = () => {
      if (idleTimer !== null) {
        window.clearTimeout(idleTimer);
        idleTimer = null;
      }
      const latest = getLatestActivityTs();
      const elapsed = Date.now() - latest;
      if (elapsed >= IDLE_TIMEOUT_MS) {
        void performIdleLogout(true);
        return;
      }
      const remaining = Math.max(1000, IDLE_TIMEOUT_MS - elapsed);
      idleTimer = window.setTimeout(() => {
        idleTimer = null;
        const freshLatest = getLatestActivityTs();
        if (Date.now() - freshLatest >= IDLE_TIMEOUT_MS) {
          void performIdleLogout(true);
        } else {
          scheduleIdleCheck();
        }
      }, remaining);
    };

    const recordActivity = (forcePersist = false) => {
      const now = Date.now();
      // If tab just woke up after already being idle >= 1 hour, log out instead of resetting the clock
      const prevLatest = getLatestActivityTs();
      if (now - prevLatest >= IDLE_TIMEOUT_MS) {
        void performIdleLogout(true);
        return;
      }
      lastActivityRef.current = now;
      if (forcePersist || now - lastPersistedWrite >= ACTIVITY_WRITE_THROTTLE_MS) {
        lastPersistedWrite = now;
        writeLastActivityAt(now);
        scheduleIdleCheck();
      }
    };

    const handleActiveInteraction = () => recordActivity(true);
    const handlePassiveMotion = () => recordActivity(false);

    const handleVisibilityOrFocus = () => {
      if (document.visibilityState === 'visible') {
        const latest = getLatestActivityTs();
        if (Date.now() - latest >= IDLE_TIMEOUT_MS) {
          void performIdleLogout(true);
        } else {
          scheduleIdleCheck();
        }
      }
    };

    const handleStorageSync = (e: StorageEvent) => {
      if (e.key === IDLE_LOGOUT_BROADCAST_KEY && e.newValue) {
        void performIdleLogout(false);
        return;
      }
      if (e.key === LAST_ACTIVITY_STORAGE_KEY && e.newValue) {
        const ts = Number(e.newValue);
        if (Number.isFinite(ts) && ts > lastActivityRef.current) {
          lastActivityRef.current = ts;
          scheduleIdleCheck();
        }
      }
    };

    // Initialize activity clock if missing, otherwise verify elapsed time immediately
    const initialStored = readLastActivityAt();
    if (initialStored === null) {
      const now = Date.now();
      lastActivityRef.current = now;
      lastPersistedWrite = now;
      writeLastActivityAt(now);
    } else if (Date.now() - initialStored >= IDLE_TIMEOUT_MS) {
      void performIdleLogout(true);
      return;
    } else {
      lastActivityRef.current = Math.max(lastActivityRef.current, initialStored);
    }

    scheduleIdleCheck();

    window.addEventListener('pointerdown', handleActiveInteraction, { passive: true });
    window.addEventListener('keydown', handleActiveInteraction, { passive: true });
    window.addEventListener('touchstart', handleActiveInteraction, { passive: true });
    window.addEventListener('mousemove', handlePassiveMotion, { passive: true });
    window.addEventListener('wheel', handlePassiveMotion, { passive: true });
    window.addEventListener('scroll', handlePassiveMotion, { passive: true, capture: true });
    window.addEventListener('focus', handleVisibilityOrFocus);
    document.addEventListener('visibilitychange', handleVisibilityOrFocus);
    window.addEventListener('storage', handleStorageSync);

    return () => {
      if (idleTimer !== null) {
        window.clearTimeout(idleTimer);
      }
      window.removeEventListener('pointerdown', handleActiveInteraction);
      window.removeEventListener('keydown', handleActiveInteraction);
      window.removeEventListener('touchstart', handleActiveInteraction);
      window.removeEventListener('mousemove', handlePassiveMotion);
      window.removeEventListener('wheel', handlePassiveMotion);
      window.removeEventListener('scroll', handlePassiveMotion, true);
      window.removeEventListener('focus', handleVisibilityOrFocus);
      document.removeEventListener('visibilitychange', handleVisibilityOrFocus);
      window.removeEventListener('storage', handleStorageSync);
    };
  }, [user, performIdleLogout]);

  const loginLocal = useCallback(
    async (
      identifier: string,
      password: string,
      rememberMe = true
    ): Promise<{ ok: boolean; user?: AppUserAccount; error?: string }> => {
      setSigningIn(true);
      setAuthError(null);
      try {
        const res = await apiFetch<AuthResponse>('/api/auth/login', {
          method: 'POST',
          body: JSON.stringify({ identifier, password, rememberMe }),
        });
        if (!res.ok || !res.data?.user) {
          const msg = res.error || 'Gagal masuk. Periksa email/username dan password Anda.';
          setAuthError(msg);
          return { ok: false, error: msg };
        }
        if (res.data.token) {
          setAuthToken(res.data.token);
        }
        if (typeof res.data.dbConnected === 'boolean') {
          setDbConnected(res.data.dbConnected);
          setDbConnectionStatus(res.data.dbConnected);
        }
        const now = Date.now();
        lastActivityRef.current = now;
        writeLastActivityAt(now);
        setIdleLogoutNotice(false);
        setUser(res.data.user);
        return { ok: true, user: res.data.user };
      } catch (err) {
        const msg = err instanceof Error ? err.message : 'Gagal menghubungi server login.';
        setAuthError(msg);
        return { ok: false, error: msg };
      } finally {
        setSigningIn(false);
      }
    },
    []
  );

  const logoutLocal = useCallback(async () => {
    setAuthError(null);
    setIdleLogoutNotice(false);
    clearLastActivityAt();
    try {
      await apiFetch('/api/auth/logout', { method: 'POST', silent: true });
    } catch {
      // Ignore network errors on logout
    } finally {
      setAuthToken(null);
      setUser(null);
    }
  }, []);

  const refreshSession = useCallback(async () => {
    await syncHealthAndSession();
  }, [syncHealthAndSession]);

  return (
    <AuthContext.Provider
      value={{
        user,
        authReady,
        dbConnected,
        dbWarning,
        signingIn,
        authError,
        idleLogoutNotice,
        clearIdleLogoutNotice,
        loginLocal,
        logoutLocal,
        refreshSession,
      }}
    >
      {children}
    </AuthContext.Provider>
  );
};

export function useAuth(): AuthContextValue {
  const ctx = useContext(AuthContext);
  if (!ctx) throw new Error('useAuth must be used within AuthProvider');
  return ctx;
}
