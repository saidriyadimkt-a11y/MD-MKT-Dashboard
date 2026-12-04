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
  loginLocal: (
    identifier: string,
    password: string,
    rememberMe?: boolean
  ) => Promise<{ ok: boolean; user?: AppUserAccount; error?: string }>;
  logoutLocal: () => Promise<void>;
  refreshSession: () => Promise<void>;
}

const AuthContext = createContext<AuthContextValue | null>(null);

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

  const userRef = useRef<AppUserAccount | null>(null);
  userRef.current = user;
  const dbConnectedRef = useRef(false);
  dbConnectedRef.current = dbConnected;
  const lastTransientFailureRef = useRef(false);
  const syncInFlightRef = useRef(false);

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
  }, []);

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
    try {
      await apiFetch('/api/auth/logout', { method: 'POST' });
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
