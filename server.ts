import 'dotenv/config';
import express from 'express';
import type { NextFunction, Request, Response } from 'express';
import cors from 'cors';
import fs from 'node:fs';
import path from 'node:path';
import { SERVER_CONFIG } from './server/config.ts';
import {
  attachOptionalAuth,
  createRateLimiter,
  requestAuditLogger,
  securityHeaders,
} from './server/security.ts';
import aiRoutes from './server/routes/ai.ts';
import healthAndAdminRoutes from './server/routes/healthAndAdmin.ts';

async function startServer() {
  const app = express();
  app.set('trust proxy', 1);

  const allowedOrigins = (process.env.ALLOWED_ORIGINS || '')
    .split(',')
    .map((s) => s.trim())
    .filter(Boolean);
  if (process.env.APP_URL && process.env.APP_URL !== 'MY_APP_URL') {
    allowedOrigins.push(process.env.APP_URL);
  }

  app.use(securityHeaders);
  app.use(
    cors({
      origin: (origin, callback) => {
        if (!origin) {
          callback(null, true);
          return;
        }
        const isLocal = origin.startsWith('http://localhost:') || origin.startsWith('http://127.0.0.1:');
        const isAiStudioPreview = origin.endsWith('.run.app');
        if (isLocal || isAiStudioPreview || allowedOrigins.includes(origin)) {
          callback(null, true);
        } else {
          callback(new Error('Origin not allowed by CORS policy'));
        }
      },
      credentials: false,
    }),
  );

  app.use(express.json({ limit: SERVER_CONFIG.maxJsonBodyBytes }));
  app.use(attachOptionalAuth);
  app.use(requestAuditLogger);

  const generalApiLimiter = createRateLimiter({
    windowMs: 60 * 1000,
    maxRequests: 240,
    keyPrefix: 'api',
  });
  app.use('/api', generalApiLimiter);
  app.use('/api', healthAndAdminRoutes);
  app.use('/api/ai', aiRoutes);

  // Explicit /api/* JSON 404 guard (prevents falling through to Vite/static index.html SPA fallback)
  app.use('/api', (req: Request, res: Response) => {
    res.status(404).json({
      error: `API route not found: ${req.method} ${req.originalUrl}`,
    });
  });

  // Explicit API JSON error handler (prevents Express default HTML error page on /api exceptions)
  app.use('/api', (err: unknown, _req: Request, res: Response, _next: NextFunction) => {
    const statusCandidate =
      typeof err === 'object' && err !== null
        ? Number((err as { statusCode?: unknown; status?: unknown }).statusCode ?? (err as { status?: unknown }).status)
        : NaN;
    const status = Number.isInteger(statusCandidate) && statusCandidate >= 400 && statusCandidate < 600 ? statusCandidate : 500;
    const message = err instanceof Error ? err.message : 'Unexpected server error';
    res.status(status).json({ error: message });
  });

  const isProd = process.env.NODE_ENV === 'production';
  const distDir = path.resolve(process.cwd(), 'dist');

  if (!isProd || !fs.existsSync(distDir)) {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: {
        middlewareMode: true,
        hmr: process.env.DISABLE_HMR !== 'true',
      },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    app.use(express.static(distDir));
    app.get('*', (_req: Request, res: Response) => {
      res.sendFile(path.join(distDir, 'index.html'));
    });
  }

  app.listen(SERVER_CONFIG.port, '0.0.0.0', () => {
    console.log(`SheetCraft Studio server listening on port ${SERVER_CONFIG.port}`);
  });
}

startServer().catch((err) => {
  console.error('Failed to start SheetCraft Studio server:', err);
  process.exit(1);
});
