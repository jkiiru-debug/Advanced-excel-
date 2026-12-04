import type { NextFunction, Request, Response } from 'express';
import { createRemoteJWKSet, jwtVerify } from 'jose';
import { loadFirebaseProjectConfig, SERVER_CONFIG } from './config.ts';

export interface AuthenticatedUser {
  uid: string;
  email: string | null;
  emailVerified: boolean;
  isAdmin: boolean;
}

export interface RequestWithUser extends Request {
  authUser?: AuthenticatedUser | null;
}

export interface AuditEvent {
  id: string;
  timestamp: string;
  method: string;
  path: string;
  statusCode: number;
  uid: string | null;
  durationMs: number;
  summary: string;
}

const serverAuditBuffer: AuditEvent[] = [];
const MAX_AUDIT_BUFFER = 250;

export function recordServerAudit(event: Omit<AuditEvent, 'id' | 'timestamp'>): void {
  serverAuditBuffer.unshift({
    id: `srv_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`,
    timestamp: new Date().toISOString(),
    ...event,
  });
  if (serverAuditBuffer.length > MAX_AUDIT_BUFFER) {
    serverAuditBuffer.length = MAX_AUDIT_BUFFER;
  }
}

export function getRecentServerAuditLogs(): AuditEvent[] {
  return [...serverAuditBuffer];
}

// Security headers suitable for AI Studio iframe & enterprise SaaS
export function securityHeaders(_req: Request, res: Response, next: NextFunction): void {
  res.setHeader('X-Content-Type-Options', 'nosniff');
  res.setHeader('Referrer-Policy', 'strict-origin-when-cross-origin');
  res.setHeader('Permissions-Policy', 'camera=(), microphone=(), geolocation=()');
  res.setHeader('X-DNS-Prefetch-Control', 'off');
  next();
}

// Sliding window in-memory rate limiter
interface RateBucket {
  timestamps: number[];
}

const rateBuckets = new Map<string, RateBucket>();
const MAX_RATE_BUCKETS = 10000;

export function pruneExpiredRateBuckets(cutoffMs: number): void {
  for (const [k, b] of rateBuckets.entries()) {
    const active = b.timestamps.filter((t) => t > cutoffMs);
    if (active.length === 0) {
      rateBuckets.delete(k);
    } else {
      b.timestamps = active;
    }
  }
  while (rateBuckets.size > MAX_RATE_BUCKETS) {
    const oldestKey = rateBuckets.keys().next().value;
    if (!oldestKey) break;
    rateBuckets.delete(oldestKey);
  }
}

export function getRateLimiterBucketCount(): number {
  return rateBuckets.size;
}

export function createRateLimiter(options: { windowMs: number; maxRequests: number; keyPrefix: string }) {
  return (req: RequestWithUser, res: Response, next: NextFunction): void => {
    const now = Date.now();
    const cutoff = now - options.windowMs;
    if (rateBuckets.size > MAX_RATE_BUCKETS / 2) {
      pruneExpiredRateBuckets(cutoff);
    }

    const identity = req.authUser?.uid || req.ip || 'anonymous';
    const key = `${options.keyPrefix}:${identity}`;
    const bucket = rateBuckets.get(key) || { timestamps: [] };
    bucket.timestamps = bucket.timestamps.filter((t) => t > cutoff);

    if (bucket.timestamps.length >= options.maxRequests) {
      rateBuckets.set(key, bucket);
      res.status(429).json({
        error: 'Rate limit exceeded. Please wait before sending additional requests.',
        retryAfterSeconds: Math.ceil(options.windowMs / 1000),
      });
      return;
    }

    bucket.timestamps.push(now);
    rateBuckets.set(key, bucket);
    next();
  };
}

const FIREBASE_JWKS = createRemoteJWKSet(
  new URL('https://www.googleapis.com/service_accounts/v1/jwk/securetoken@system.gserviceaccount.com'),
);

async function verifyBearerToken(token: string): Promise<AuthenticatedUser | null> {
  const fbConfig = loadFirebaseProjectConfig();
  if (!fbConfig) return null;

  const { payload } = await jwtVerify(token, FIREBASE_JWKS, {
    issuer: `https://securetoken.google.com/${fbConfig.projectId}`,
    audience: fbConfig.projectId,
  });

  const uid = typeof payload.sub === 'string' ? payload.sub : '';
  if (!uid) return null;

  const email = typeof payload.email === 'string' ? payload.email : null;
  const emailVerified = payload.email_verified === true;
  const isAdmin = Boolean(email && emailVerified && email.toLowerCase() === SERVER_CONFIG.adminBootstrapEmail.toLowerCase());

  return { uid, email, emailVerified, isAdmin };
}

export async function attachOptionalAuth(req: RequestWithUser, _res: Response, next: NextFunction): Promise<void> {
  const header = req.headers.authorization;
  if (!header || !header.startsWith('Bearer ')) {
    req.authUser = null;
    next();
    return;
  }

  const token = header.slice(7).trim();
  if (!token) {
    req.authUser = null;
    next();
    return;
  }

  try {
    req.authUser = await verifyBearerToken(token);
  } catch {
    req.authUser = null;
  }
  next();
}

export async function requireAuthenticatedUser(req: RequestWithUser, res: Response, next: NextFunction): Promise<void> {
  const header = req.headers.authorization;
  if (!header || !header.startsWith('Bearer ')) {
    res.status(401).json({ error: 'Authentication required. Please sign in to access this endpoint.' });
    return;
  }

  const token = header.slice(7).trim();
  try {
    const user = await verifyBearerToken(token);
    if (!user) {
      res.status(401).json({ error: 'Invalid or expired authentication token.' });
      return;
    }
    req.authUser = user;
    next();
  } catch {
    res.status(401).json({ error: 'Authentication token verification failed.' });
  }
}

export async function requireAdminUser(req: RequestWithUser, res: Response, next: NextFunction): Promise<void> {
  let authenticated = false;
  await requireAuthenticatedUser(req, res, () => {
    authenticated = true;
  });
  if (!authenticated || res.headersSent) {
    return;
  }
  if (!req.authUser?.isAdmin) {
    recordServerAudit({
      method: req.method,
      path: req.path,
      statusCode: 403,
      uid: req.authUser?.uid || null,
      durationMs: 0,
      summary: 'Denied admin access attempt',
    });
    res.status(403).json({ error: 'Administrator privileges required.' });
    return;
  }
  next();
}

export function sanitizeUserPrompt(input: unknown, maxLength = 8000): string {
  if (typeof input !== 'string') return '';
  return input.replace(/\u0000/g, '').trim().slice(0, maxLength);
}

export function requestAuditLogger(req: RequestWithUser, res: Response, next: NextFunction): void {
  if (!req.path.startsWith('/api/')) {
    next();
    return;
  }
  const start = Date.now();
  res.on('finish', () => {
    recordServerAudit({
      method: req.method,
      path: req.path,
      statusCode: res.statusCode,
      uid: req.authUser?.uid || null,
      durationMs: Date.now() - start,
      summary: `${req.method} ${req.path} -> ${res.statusCode}`,
    });
  });
  next();
}
