import express, { type NextFunction, type Request, type Response } from 'express';
import path from 'path';
import { fileURLToPath } from 'url';
import dotenv from 'dotenv';
import {
  AnalyzeHttpError,
  type AnalyzeRequestBody,
  executeRetailAiAnalysis,
} from './server/aiAnalyze.ts';
import {
  type ChatbotReplyRequestBody,
  executeChatbotAiReply,
} from './server/aiChatbot.ts';
import { registerWhatsAppRoutes } from './server/whatsappCloud.ts';
import { closeDatabasePool, initDatabase, getPool, isPgAvailable } from './server/db.ts';
import { createAuthMiddleware, getFallbackUsers, toPublicUser } from './server/auth.ts';
import { registerApiRoutes } from './server/routes.ts';
import type { UserPermissions } from './src/types/retail.ts';

dotenv.config();

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const PORT = Number(process.env.PORT || 3000);

async function startServer() {
  await initDatabase();

  const app = express();
  app.disable('x-powered-by');
  app.set('trust proxy', true);

  // Baseline security headers for public VPS deployment
  app.use((_req, res, next) => {
    res.setHeader('X-Content-Type-Options', 'nosniff');
    res.setHeader('X-Frame-Options', 'SAMEORIGIN');
    res.setHeader('Referrer-Policy', 'strict-origin-when-cross-origin');
    res.setHeader('Permissions-Policy', 'camera=(), microphone=(), geolocation=()');
    next();
  });

  app.use(
    express.json({
      limit: '200mb',
      verify: (req, _res, buf) => {
        if ((req.url || '').startsWith('/api/whatsapp/webhook')) {
          (req as Request & { rawBody?: Buffer }).rawBody = Buffer.from(buf);
        }
      },
    })
  );

  // Ensure malformed JSON payloads on /api/* return structured JSON instead of Express HTML error pages
  app.use((err: unknown, req: Request, res: Response, next: NextFunction) => {
    if (req.path.startsWith('/api/')) {
      const status =
        typeof (err as { status?: unknown })?.status === 'number'
          ? (err as { status: number }).status
          : 400;
      const message =
        err instanceof Error ? err.message : 'Format permintaan API tidak valid.';
      return res.status(status).json({ error: message });
    }
    return next(err);
  });

  process.on('unhandledRejection', (reason) => {
    console.error('[Server UnhandledRejection]', reason);
  });

  registerApiRoutes(app);

  const requireAuthForAi = createAuthMiddleware(async (userId) => {
    if (!isPgAvailable()) {
      const fb = getFallbackUsers().find((u) => u.id === userId);
      return fb ? toPublicUser(fb) : null;
    }
    const result = await getPool().query<{
      id: string;
      email: string;
      username: string;
      full_name: string;
      role: string;
      job_title: string | null;
      is_active: boolean;
      permissions: UserPermissions;
      created_at_iso: string;
      last_login_iso: string | null;
    }>(
      'SELECT id, email, username, full_name, role, job_title, is_active, permissions, created_at_iso, last_login_iso FROM users WHERE id = $1 LIMIT 1',
      [userId]
    );
    if (result.rows.length === 0) return null;
    const row = result.rows[0];
    return {
      id: row.id,
      email: row.email,
      username: row.username,
      fullName: row.full_name,
      role: row.role,
      ...(row.job_title ? { jobTitle: row.job_title } : {}),
      isActive: row.is_active,
      permissions: row.permissions,
      createdAtISO: row.created_at_iso,
      ...(row.last_login_iso ? { lastLoginISO: row.last_login_iso } : {}),
    };
  });

  app.post('/api/ai/analyze', requireAuthForAi, async (req, res) => {
    try {
      const result = await executeRetailAiAnalysis((req.body || {}) as AnalyzeRequestBody);
      return res.json(result);
    } catch (error: unknown) {
      if (error instanceof AnalyzeHttpError) {
        return res.status(error.statusCode).json({ error: error.message });
      }
      const errMessage =
        error instanceof Error ? error.message : 'Terjadi kesalahan pada proses analisa AI.';
      console.error('Error in /api/ai/analyze:', error);
      return res.status(500).json({ error: errMessage });
    }
  });

  app.post('/api/chatbot/reply', requireAuthForAi, async (req, res) => {
    try {
      const result = await executeChatbotAiReply((req.body || {}) as ChatbotReplyRequestBody);
      return res.json(result);
    } catch (error: unknown) {
      if (error instanceof AnalyzeHttpError) {
        return res.status(error.statusCode).json({ error: error.message });
      }
      const errMessage =
        error instanceof Error ? error.message : 'Terjadi kesalahan saat memproses balasan AI CS.';
      console.error('Error in /api/chatbot/reply:', error);
      return res.status(500).json({ error: errMessage });
    }
  });

  // Official Meta WhatsApp Business Cloud API Webhook & PostgreSQL CS Endpoints
  registerWhatsAppRoutes(app, requireAuthForAi);

  // Never let unknown /api/* routes fall through to Vite/SPA HTML fallback
  app.all('/api/*', (_req, res) => {
    return res.status(404).json({ error: 'Endpoint API tidak ditemukan.' });
  });

  if (process.env.NODE_ENV !== 'production') {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(__dirname, 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distDir, 'index.html'));
    });
  }

  const httpServer = app.listen(PORT, '0.0.0.0', () => {
    console.log(`Server running on http://0.0.0.0:${PORT}`);
  });

  const handleGracefulShutdown = (signal: string) => {
    console.log(`[Server] Menerima ${signal}, menutup HTTP server & PostgreSQL pool...`);
    httpServer.close(() => {
      void closeDatabasePool().finally(() => process.exit(0));
    });
    setTimeout(() => {
      void closeDatabasePool().finally(() => process.exit(0));
    }, 5000).unref();
  };
  process.on('SIGINT', () => handleGracefulShutdown('SIGINT'));
  process.on('SIGTERM', () => handleGracefulShutdown('SIGTERM'));
}

startServer().catch((err) => {
  console.error('Failed to start server:', err);
  process.exit(1);
});
