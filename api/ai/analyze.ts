import type { IncomingMessage, ServerResponse } from 'node:http';
import {
  AnalyzeHttpError,
  type AnalyzeRequestBody,
  executeRetailAiAnalysis,
} from '../../server/aiAnalyze';
import { SESSION_COOKIE_NAME, verifySessionToken } from '../../server/auth';

interface VercelLikeRequest extends IncomingMessage {
  body?: unknown;
  method?: string;
}

interface VercelLikeResponse extends ServerResponse {
  status?: (code: number) => VercelLikeResponse;
  json?: (payload: unknown) => void;
}

function sendJson(res: VercelLikeResponse, statusCode: number, payload: unknown): void {
  if (typeof res.status === 'function') {
    const target = res.status(statusCode);
    if (typeof target.json === 'function') {
      target.json(payload);
      return;
    }
  }
  res.statusCode = statusCode;
  res.setHeader('Content-Type', 'application/json; charset=utf-8');
  res.end(JSON.stringify(payload));
}

async function readRawJsonBody(req: VercelLikeRequest): Promise<AnalyzeRequestBody> {
  if (req.body && typeof req.body === 'object') {
    return req.body as AnalyzeRequestBody;
  }
  if (typeof req.body === 'string') {
    return JSON.parse(req.body || '{}') as AnalyzeRequestBody;
  }

  const chunks: Buffer[] = [];
  let totalBytes = 0;
  const maxBytes = 2 * 1024 * 1024;

  for await (const chunk of req) {
    const buf = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk);
    totalBytes += buf.length;
    if (totalBytes > maxBytes) {
      throw new AnalyzeHttpError(413, 'Ukuran data analisa terlalu besar (maksimal 2MB).');
    }
    chunks.push(buf);
  }

  const raw = Buffer.concat(chunks).toString('utf8').trim();
  if (!raw) return {};
  return JSON.parse(raw) as AnalyzeRequestBody;
}

export default async function handler(
  req: VercelLikeRequest,
  res: VercelLikeResponse
): Promise<void> {
  if (req.method !== 'POST') {
    res.setHeader('Allow', 'POST');
    sendJson(res, 405, {
      error: 'Metode tidak diizinkan. Gunakan POST untuk /api/ai/analyze.',
    });
    return;
  }

  // Require valid JWT Bearer token or HttpOnly session cookie
  let token = '';
  const authHeader = req.headers.authorization;
  if (typeof authHeader === 'string' && authHeader.toLowerCase().startsWith('bearer ')) {
    token = authHeader.slice(7).trim();
  } else if (typeof req.headers.cookie === 'string') {
    const parts = req.headers.cookie.split(';');
    for (const part of parts) {
      const idx = part.indexOf('=');
      if (idx > 0 && part.slice(0, idx).trim() === SESSION_COOKIE_NAME) {
        try {
          token = decodeURIComponent(part.slice(idx + 1).trim());
        } catch {
          token = part.slice(idx + 1).trim();
        }
        break;
      }
    }
  }
  if (!token || !verifySessionToken(token)) {
    sendJson(res, 401, {
      error: 'Sesi login diperlukan atau tidak valid. Silakan masuk terlebih dahulu.',
    });
    return;
  }

  let body: AnalyzeRequestBody;
  try {
    body = await readRawJsonBody(req);
  } catch (err) {
    if (err instanceof AnalyzeHttpError) {
      sendJson(res, err.statusCode, { error: err.message });
      return;
    }
    sendJson(res, 400, { error: 'Format body JSON tidak valid.' });
    return;
  }

  try {
    const result = await executeRetailAiAnalysis(body);
    sendJson(res, 200, result);
  } catch (error: unknown) {
    if (error instanceof AnalyzeHttpError) {
      sendJson(res, error.statusCode, { error: error.message });
      return;
    }
    const errMessage =
      error instanceof Error ? error.message : 'Terjadi kesalahan pada proses analisa AI.';
    console.error('Error in Vercel /api/ai/analyze:', error);
    sendJson(res, 500, { error: errMessage });
  }
}
