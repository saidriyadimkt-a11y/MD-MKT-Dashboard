import crypto from 'crypto';
import bcrypt from 'bcryptjs';
import type { NextFunction, Request, Response } from 'express';
import type { AppUserAccount, RoleTemplate, UserPermissions } from '../src/types/retail.ts';
import { SERVER_DEFAULT_ADMIN_SPEC, SERVER_INITIAL_ROLE_TEMPLATES } from './seedDefaults.ts';

export const SESSION_COOKIE_NAME = 'rp_session';
const TOKEN_TTL_SEC = 60 * 60 * 24 * 7; // 7 days
const BCRYPT_ROUNDS = 12;

const EPHEMERAL_FALLBACK_SECRET = crypto.randomBytes(32).toString('hex');
let didWarnMissingJwtSecret = false;

function getJwtSigningSecret(): string {
  const configured = (process.env.JWT_SECRET || process.env.SESSION_SECRET || '').trim();
  if (configured.length >= 16) {
    return configured;
  }
  if (!didWarnMissingJwtSecret) {
    didWarnMissingJwtSecret = true;
    console.warn(
      '⚠️ [SECURITY] JWT_SECRET / SESSION_SECRET belum dikonfigurasi (min 16 karakter) di .env. Menggunakan kunci acak sementara — sesi akan reset saat server restart. WAJIB set JWT_SECRET di .env untuk VPS produksi!'
    );
  }
  return EPHEMERAL_FALLBACK_SECRET;
}

export interface PublicAuthUser {
  id: string;
  email: string;
  username: string;
  fullName: string;
  role: string;
  jobTitle?: string;
  isActive: boolean;
  permissions: UserPermissions;
  createdAtISO: string;
  lastLoginISO?: string;
}

export interface SessionClaims {
  sub: string;
  userId: string;
  username: string;
  email: string;
  iat: number; // unix seconds (RFC 7519)
  exp: number; // unix seconds (RFC 7519)
}

export interface AuthenticatedRequest extends Request {
  authUser?: PublicAuthUser;
  authMode?: 'bearer' | 'cookie';
}

export function normalizeIdentifier(val: string): string {
  return val.trim().toLowerCase();
}

const KNOWN_WEAK_PASSWORDS = [
  'admin123',
  'admin',
  '123456',
  '12345678',
  'password',
  'password123',
  'qwerty',
  'ngagel123',
  'analis123',
];

export function validateStrongPassword(plain: string): { ok: true } | { ok: false; reason: string } {
  if (!plain || plain.length < 12) {
    return { ok: false, reason: 'Password harus minimal 12 karakter.' };
  }
  if (KNOWN_WEAK_PASSWORDS.includes(plain.trim().toLowerCase())) {
    return { ok: false, reason: 'Password terlalu umum dan tidak diperbolehkan.' };
  }
  if (!/[a-z]/.test(plain) || !/[A-Z]/.test(plain) || !/\d/.test(plain)) {
    return {
      ok: false,
      reason: 'Password harus mengandung huruf besar, huruf kecil, dan angka.',
    };
  }
  return { ok: true };
}

export function generateStrongPassword(length = 20): string {
  const upper = 'ABCDEFGHJKLMNPQRSTUVWXYZ';
  const lower = 'abcdefghijkmnopqrstuvwxyz';
  const digits = '23456789';
  const symbols = '!@#$%^&*-_=+';
  const all = upper + lower + digits + symbols;
  const chars: string[] = [
    upper[crypto.randomInt(upper.length)],
    lower[crypto.randomInt(lower.length)],
    digits[crypto.randomInt(digits.length)],
    symbols[crypto.randomInt(symbols.length)],
  ];
  while (chars.length < Math.max(12, length)) {
    chars.push(all[crypto.randomInt(all.length)]);
  }
  // Fisher-Yates shuffle with CSPRNG
  for (let i = chars.length - 1; i > 0; i--) {
    const j = crypto.randomInt(i + 1);
    [chars[i], chars[j]] = [chars[j], chars[i]];
  }
  return chars.join('');
}

export function hashPassword(plain: string): string {
  return bcrypt.hashSync(plain, BCRYPT_ROUNDS);
}

export function isBcryptHash(storedHash: string): boolean {
  return /^\$2[aby]\$\d{2}\$/.test(storedHash);
}

export function needsPasswordRehash(storedHash: string): boolean {
  return !isBcryptHash(storedHash);
}

export function verifyPassword(plain: string, storedHash: string): boolean {
  if (!storedHash || !plain) return false;
  if (isBcryptHash(storedHash)) {
    try {
      return bcrypt.compareSync(plain, storedHash);
    } catch {
      return false;
    }
  }
  // Backward compatibility for legacy scrypt hashes (auto-upgraded to bcrypt upon login)
  if (storedHash.startsWith('scrypt$')) {
    const parts = storedHash.split('$');
    if (parts.length !== 3) return false;
    const [, salt, expectedHex] = parts;
    if (!salt || !expectedHex) return false;
    try {
      const actualBuf = crypto.scryptSync(plain, salt, 64);
      const expectedBuf = Buffer.from(expectedHex, 'hex');
      if (actualBuf.length !== expectedBuf.length) return false;
      return crypto.timingSafeEqual(actualBuf, expectedBuf);
    } catch {
      return false;
    }
  }
  return false;
}

export function isKnownWeakPasswordHash(storedHash: string): boolean {
  if (!storedHash) return true;
  for (const weak of KNOWN_WEAK_PASSWORDS) {
    if (verifyPassword(weak, storedHash)) {
      return true;
    }
  }
  return false;
}

// In-memory brute-force protection for /api/auth/login
const LOGIN_RATE_WINDOW_MS = 15 * 60 * 1000;
const LOGIN_RATE_MAX_FAILURES = 12;
const loginFailuresMap = new Map<string, { count: number; resetAt: number }>();

export function checkLoginRateLimit(key: string): { allowed: boolean; retryAfterSec: number } {
  const now = Date.now();
  const entry = loginFailuresMap.get(key);
  if (!entry) return { allowed: true, retryAfterSec: 0 };
  if (now >= entry.resetAt) {
    loginFailuresMap.delete(key);
    return { allowed: true, retryAfterSec: 0 };
  }
  if (entry.count >= LOGIN_RATE_MAX_FAILURES) {
    return { allowed: false, retryAfterSec: Math.max(1, Math.ceil((entry.resetAt - now) / 1000)) };
  }
  return { allowed: true, retryAfterSec: 0 };
}

export function recordLoginFailure(key: string): void {
  const now = Date.now();
  const entry = loginFailuresMap.get(key);
  if (!entry || now >= entry.resetAt) {
    loginFailuresMap.set(key, { count: 1, resetAt: now + LOGIN_RATE_WINDOW_MS });
  } else {
    entry.count += 1;
  }
  if (loginFailuresMap.size > 5000) {
    for (const [k, v] of loginFailuresMap.entries()) {
      if (now >= v.resetAt) loginFailuresMap.delete(k);
    }
  }
}

export function clearLoginFailures(key: string): void {
  loginFailuresMap.delete(key);
}

function base64UrlEncode(input: string | Buffer): string {
  return Buffer.from(input)
    .toString('base64')
    .replace(/=/g, '')
    .replace(/\+/g, '-')
    .replace(/\//g, '_');
}

function base64UrlDecode(input: string): string {
  const pad = input.length % 4 === 0 ? '' : '='.repeat(4 - (input.length % 4));
  const b64 = input.replace(/-/g, '+').replace(/_/g, '/') + pad;
  return Buffer.from(b64, 'base64').toString('utf8');
}

const JWT_HEADER_B64 = base64UrlEncode(JSON.stringify({ alg: 'HS256', typ: 'JWT' }));

export function signSessionToken(user: { id: string; username: string; email: string }): string {
  const nowSec = Math.floor(Date.now() / 1000);
  const payload: SessionClaims = {
    sub: user.id,
    userId: user.id,
    username: user.username,
    email: user.email,
    iat: nowSec,
    exp: nowSec + TOKEN_TTL_SEC,
  };
  const encodedPayload = base64UrlEncode(JSON.stringify(payload));
  const signingInput = `${JWT_HEADER_B64}.${encodedPayload}`;
  const signature = crypto
    .createHmac('sha256', getJwtSigningSecret())
    .update(signingInput)
    .digest();
  return `${signingInput}.${base64UrlEncode(signature)}`;
}

export function verifySessionToken(token: string): SessionClaims | null {
  try {
    const parts = token.split('.');
    if (parts.length !== 3) return null;
    const [encodedHeader, encodedPayload, sigPart] = parts;
    if (!encodedHeader || !encodedPayload || !sigPart) return null;

    const header = JSON.parse(base64UrlDecode(encodedHeader)) as { alg?: string; typ?: string };
    if (header.alg !== 'HS256') return null;

    const signingInput = `${encodedHeader}.${encodedPayload}`;
    const expectedSig = crypto
      .createHmac('sha256', getJwtSigningSecret())
      .update(signingInput)
      .digest();
    const expectedSigB64 = base64UrlEncode(expectedSig);

    const a = Buffer.from(sigPart, 'utf8');
    const b = Buffer.from(expectedSigB64, 'utf8');
    if (a.length !== b.length || !crypto.timingSafeEqual(a, b)) {
      return null;
    }

    const parsed = JSON.parse(base64UrlDecode(encodedPayload)) as Partial<SessionClaims>;
    const nowSec = Math.floor(Date.now() / 1000);
    if (
      typeof parsed.userId !== 'string' ||
      typeof parsed.username !== 'string' ||
      typeof parsed.exp !== 'number' ||
      parsed.exp < nowSec
    ) {
      return null;
    }
    return parsed as SessionClaims;
  } catch {
    return null;
  }
}

function parseCookies(cookieHeader: string | undefined): Record<string, string> {
  const out: Record<string, string> = {};
  if (!cookieHeader) return out;
  const pairs = cookieHeader.split(';');
  for (const pair of pairs) {
    const idx = pair.indexOf('=');
    if (idx <= 0) continue;
    const key = pair.slice(0, idx).trim();
    const val = pair.slice(idx + 1).trim();
    if (key) {
      try {
        out[key] = decodeURIComponent(val);
      } catch {
        out[key] = val;
      }
    }
  }
  return out;
}

export function extractAuthToken(req: Request): {
  token: string | null;
  mode: 'bearer' | 'cookie' | null;
} {
  const authHeader = req.headers.authorization;
  if (typeof authHeader === 'string' && authHeader.toLowerCase().startsWith('bearer ')) {
    const token = authHeader.slice(7).trim();
    if (token) return { token, mode: 'bearer' };
  }
  const cookies = parseCookies(req.headers.cookie);
  const cookieToken = cookies[SESSION_COOKIE_NAME];
  if (cookieToken) {
    return { token: cookieToken, mode: 'cookie' };
  }
  return { token: null, mode: null };
}

function isHttpsRequest(req: Request): boolean {
  if (req.secure) return true;
  const xfProto = req.headers['x-forwarded-proto'];
  if (typeof xfProto === 'string' && xfProto.split(',')[0].trim().toLowerCase() === 'https') {
    return true;
  }
  return false;
}

export function setSessionCookie(req: Request, res: Response, token: string): void {
  const https = isHttpsRequest(req);
  const parts = [
    `${SESSION_COOKIE_NAME}=${encodeURIComponent(token)}`,
    'HttpOnly',
    'Path=/',
    `Max-Age=${TOKEN_TTL_SEC}`,
  ];
  if (https) {
    parts.push('Secure', 'SameSite=Lax');
  } else {
    parts.push('SameSite=Lax');
  }
  res.setHeader('Set-Cookie', parts.join('; '));
}

export function clearSessionCookie(req: Request, res: Response): void {
  const https = isHttpsRequest(req);
  const parts = [
    `${SESSION_COOKIE_NAME}=`,
    'HttpOnly',
    'Path=/',
    'Max-Age=0',
  ];
  if (https) {
    parts.push('Secure', 'SameSite=Lax');
  } else {
    parts.push('SameSite=Lax');
  }
  res.setHeader('Set-Cookie', parts.join('; '));
}

export function verifyCsrfForCookieMutation(req: Request): boolean {
  const method = req.method.toUpperCase();
  if (method === 'GET' || method === 'HEAD' || method === 'OPTIONS') return true;
  if (req.headers['x-requested-with'] === 'XMLHttpRequest') return true;
  const origin = req.headers.origin;
  const host = (req.headers['x-forwarded-host'] || req.headers.host || '')
    .toString()
    .split(',')[0]
    .trim();
  if (origin && host) {
    try {
      const originHost = new URL(origin).host;
      return originHost === host;
    } catch {
      return false;
    }
  }
  return false;
}

export function toPublicUser(user: AppUserAccount | (PublicAuthUser & { passwordHash?: string })): PublicAuthUser {
  return {
    id: user.id,
    email: user.email || `${user.username}@local.com`,
    username: user.username,
    fullName: user.fullName,
    role: user.role,
    ...(user.jobTitle ? { jobTitle: user.jobTitle } : {}),
    isActive: user.isActive,
    permissions: user.permissions,
    createdAtISO: user.createdAtISO,
    ...(user.lastLoginISO ? { lastLoginISO: user.lastLoginISO } : {}),
  };
}

// In-memory fallback admin used ONLY when PostgreSQL is unavailable (non-production preview mode).
// Never contains a weak hardcoded password.
interface FallbackUserRecord extends PublicAuthUser {
  passwordHash: string;
}

let fallbackUsersCache: FallbackUserRecord[] | null = null;

function initFallbackUsers(): FallbackUserRecord[] {
  if (fallbackUsersCache) return fallbackUsersCache;
  const envPass = (process.env.ADMIN_INITIAL_PASSWORD || '').trim();
  const envEmail = (process.env.ADMIN_EMAIL || SERVER_DEFAULT_ADMIN_SPEC.email).trim();
  const envUsername = (process.env.ADMIN_USERNAME || SERVER_DEFAULT_ADMIN_SPEC.username).trim();

  if (!envPass) {
    fallbackUsersCache = [];
    return fallbackUsersCache;
  }

  fallbackUsersCache = [
    {
      ...SERVER_DEFAULT_ADMIN_SPEC,
      email: envEmail,
      username: envUsername,
      passwordHash: hashPassword(envPass),
    },
  ];
  return fallbackUsersCache;
}

const fallbackRoleTemplates: RoleTemplate[] = SERVER_INITIAL_ROLE_TEMPLATES.map((r) => ({
  ...r,
  permissions: {
    ...r.permissions,
    allowedMenus: [...r.permissions.allowedMenus],
    allowedNavIds: [...(r.permissions.allowedNavIds ?? [])],
    allowedBranchIds: [...r.permissions.allowedBranchIds],
  },
}));

export function getFallbackUsers(): FallbackUserRecord[] {
  return initFallbackUsers();
}

export function getFallbackRoleTemplates(): RoleTemplate[] {
  return fallbackRoleTemplates;
}

export type UserLookupFn = (userId: string) => Promise<PublicAuthUser | null>;

export function createAuthMiddleware(lookupUser: UserLookupFn) {
  return async (req: AuthenticatedRequest, res: Response, next: NextFunction) => {
    try {
      const { token, mode } = extractAuthToken(req);
      if (!token || !mode) {
        return res.status(401).json({ error: 'Sesi login diperlukan. Silakan masuk terlebih dahulu.' });
      }
      if (mode === 'cookie' && !verifyCsrfForCookieMutation(req)) {
        return res.status(403).json({ error: 'Permintaan tidak valid (CSRF validation failed).' });
      }
      const claims = verifySessionToken(token);
      if (!claims) {
        return res.status(401).json({ error: 'Sesi login tidak valid atau telah kedaluwarsa.' });
      }
      let user: PublicAuthUser | null = null;
      try {
        user = await lookupUser(claims.userId);
      } catch {
        // Retry once after brief delay on transient PG connection timeout/hiccup
        await new Promise((r) => setTimeout(r, 350));
        user = await lookupUser(claims.userId);
      }
      if (!user || !user.isActive) {
        return res.status(401).json({ error: 'Akun pengguna tidak aktif atau tidak ditemukan.' });
      }
      req.authUser = user;
      req.authMode = mode;
      return next();
    } catch (err) {
      console.error('[Auth Middleware] Gagal memverifikasi sesi:', err);
      return res.status(503).json({ error: 'Database sedang sibuk. Silakan coba lagi sebentar.' });
    }
  };
}

export function requireManageUsers(req: AuthenticatedRequest, res: Response, next: NextFunction) {
  if (!req.authUser?.permissions?.canManageUsers) {
    return res.status(403).json({ error: 'Anda tidak memiliki hak akses untuk mengelola user/role.' });
  }
  return next();
}

export function requireWriteAccess(req: AuthenticatedRequest, res: Response, next: NextFunction) {
  const p = req.authUser?.permissions;
  const hasMenuWrite =
    Boolean(p?.menuActions) &&
    Object.values(p!.menuActions!).some((a) => Boolean(a && (a.edit || a.delete)));
  const hasLegacyWrite = Boolean(
    p && (p.canEditMaster || p.canImport || p.canClearData || p.canManageUsers)
  );
  const isViewOnly =
    !p || (!hasMenuWrite && (p.accessMode === 'view_only' || !hasLegacyWrite));
  if (isViewOnly) {
    return res.status(403).json({
      error:
        'Akun Anda memiliki hak akses Hanya Lihat (View Only). Perubahan atau import data tidak diizinkan.',
    });
  }
  return next();
}
