import { globalLoading } from '../utils/globalLoading';

// Client-side REST API helper with in-memory Bearer token & CSRF header

let memoryAuthToken: string | null = null;
let dbConnectedState = false;
let dbWarningState: string | null = null;

function resolveApiLoadingTitle(url: string, method?: string): string {
  const upper = (method || 'GET').toUpperCase();
  if (url.includes('/simulasi/target/generate')) return 'Generate Target...';
  if (url.includes('/backup') || url.includes('/restore')) return 'Sinkronisasi Data...';
  if (url.includes('/api/workspace/transactions')) return 'Memuat Transaksi Periode...';
  if (url.includes('/api/workspace')) return 'Memuat Workspace...';
  if (upper === 'POST' || upper === 'PUT' || upper === 'PATCH') return 'Menyimpan Data...';
  if (upper === 'DELETE') return 'Menghapus Data...';
  return 'Memproses Data...';
}

function shouldSkipGlobalLoading(url: string, method?: string): boolean {
  const upper = (method || 'GET').toUpperCase();
  // Never pop up the blocking full-screen loader for passive GET data reads
  if (upper === 'GET') {
    return true;
  }
  if (
    url.includes('/api/health') ||
    url.includes('/api/auth/me') ||
    url.includes('/api/ai/')
  ) {
    return true;
  }
  return false;
}

export function setAuthToken(token: string | null) {
  memoryAuthToken = token;
}

export function getAuthToken(): string | null {
  return memoryAuthToken;
}

export function setDbConnectionStatus(connected: boolean, warning?: string | null) {
  dbConnectedState = connected;
  dbWarningState = warning ?? null;
}

export function isDbConnected(): boolean {
  return dbConnectedState;
}

export function getDbWarning(): string | null {
  return dbWarningState;
}

export interface ApiFetchResult<T = unknown> {
  ok: boolean;
  status: number;
  data: T | null;
  error?: string;
}

export interface ApiFetchOptions extends RequestInit {
  /** Skip triggering the global full-screen radar loading modal for background sync/backup calls */
  silent?: boolean;
  /** Optional request timeout in milliseconds so a hung request never locks loading forever */
  timeoutMs?: number;
}

export async function apiFetch<T = unknown>(
  url: string,
  options: ApiFetchOptions = {},
): Promise<ApiFetchResult<T>> {
  const { silent = false, timeoutMs, ...fetchOptions } = options;
  const headers = new Headers(fetchOptions.headers || {});

  if (!headers.has('X-Requested-With')) {
    headers.set('X-Requested-With', 'XMLHttpRequest');
  }

  if (fetchOptions.body && typeof fetchOptions.body === 'string' && !headers.has('Content-Type')) {
    headers.set('Content-Type', 'application/json');
  }

  if (memoryAuthToken && !headers.has('Authorization')) {
    headers.set('Authorization', `Bearer ${memoryAuthToken}`);
  }

  const skipLoading = silent || shouldSkipGlobalLoading(url, fetchOptions.method);
  let loadingTaskId: number | null = null;
  let loadingTimer: ReturnType<typeof setTimeout> | null = null;
  if (!skipLoading) {
    loadingTimer = setTimeout(() => {
      loadingTaskId = globalLoading.start(resolveApiLoadingTitle(url, fetchOptions.method), 15);
    }, 450);
  }

  const effectiveTimeoutMs =
    timeoutMs ??
    (url.includes('/api/workspace/dataset/')
      ? 300_000
      : url.includes('/backup') || url.includes('/simulasi/target/generate')
        ? 180_000
        : 60_000);
  const controller = !fetchOptions.signal ? new AbortController() : null;
  const abortTimer =
    controller && effectiveTimeoutMs > 0
      ? setTimeout(() => {
          controller.abort();
        }, effectiveTimeoutMs)
      : null;

  try {
    const response = await fetch(url, {
      ...fetchOptions,
      headers,
      credentials: 'same-origin',
      ...(controller ? { signal: controller.signal } : {}),
    });

    const contentType = response.headers.get('content-type') || '';
    let parsed: unknown = null;

    if (contentType.includes('application/json')) {
      try {
        parsed = await response.json();
      } catch {
        parsed = null;
      }
    } else {
      const text = await response.text();
      if (text) {
        try {
          parsed = JSON.parse(text);
        } catch {
          const trimmed = text.trim();
          if (trimmed.startsWith('<')) {
            const friendly =
              response.status === 413
                ? 'Ukuran payload terlalu besar (HTTP 413)'
                : response.status >= 500
                  ? `Server sementara tidak terjangkau (HTTP ${response.status})`
                  : `HTTP ${response.status}`;
            parsed = { message: friendly };
          } else {
            parsed = { message: trimmed.slice(0, 300) };
          }
        }
      }
    }

    if (
      parsed &&
      typeof parsed === 'object' &&
      'dbConnected' in parsed &&
      typeof (parsed as { dbConnected?: unknown }).dbConnected === 'boolean'
    ) {
      const p = parsed as { dbConnected: boolean; warning?: string };
      setDbConnectionStatus(p.dbConnected, p.warning ?? null);
    }

    if (!response.ok) {
      const errObj = parsed as { error?: string; message?: string } | null;
      return {
        ok: false,
        status: response.status,
        data: parsed as T | null,
        error: errObj?.error || errObj?.message || `HTTP ${response.status}`,
      };
    }

    return {
      ok: true,
      status: response.status,
      data: parsed as T,
    };
  } catch (err) {
    const isAbort = err instanceof DOMException && err.name === 'AbortError';
    return {
      ok: false,
      status: 0,
      data: null,
      error: isAbort
        ? 'Waktu tunggu respons server habis (timeout). Silakan coba lagi.'
        : err instanceof Error
          ? err.message
          : 'Network error',
    };
  } finally {
    if (abortTimer !== null) {
      clearTimeout(abortTimer);
    }
    if (loadingTimer !== null) {
      clearTimeout(loadingTimer);
    }
    if (loadingTaskId !== null) {
      globalLoading.finish(loadingTaskId);
    }
  }
}
