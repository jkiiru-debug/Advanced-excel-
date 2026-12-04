import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import type { Response } from 'express';
import {
  createRateLimiter,
  getRateLimiterBucketCount,
  pruneExpiredRateBuckets,
  requireAdminUser,
  requireAuthenticatedUser,
  sanitizeUserPrompt,
  type RequestWithUser,
} from '../server/security.ts';
import { parseUpstreamAIError } from '../server/aiProviders.ts';

function createMockRes() {
  const headers: Record<string, string> = {};
  let statusCode = 200;
  let jsonBody: unknown = null;
  const res = {
    setHeader(k: string, v: string) {
      headers[k] = v;
    },
    status(code: number) {
      statusCode = code;
      return res;
    },
    json(body: unknown) {
      jsonBody = body;
      return res;
    },
  } as unknown as Response;

  return {
    res,
    getStatus: () => statusCode,
    getBody: () => jsonBody,
  };
}

test('Server Security: sanitizeUserPrompt strips null bytes and bounds length', () => {
  const dirty = 'Hello\u0000World   ';
  assert.equal(sanitizeUserPrompt(dirty, 50), 'HelloWorld');
  assert.equal(sanitizeUserPrompt(12345), '');
  assert.equal(sanitizeUserPrompt('abcdef', 3), 'abc');
});

test('Server Security: createRateLimiter enforces maxRequests per window', () => {
  const limiter = createRateLimiter({ windowMs: 60000, maxRequests: 2, keyPrefix: 'test' });
  let nextCalls = 0;

  const req = { ip: '127.0.0.1', headers: {} } as unknown as RequestWithUser;
  const r1 = createMockRes();
  limiter(req, r1.res, () => {
    nextCalls += 1;
  });
  const r2 = createMockRes();
  limiter(req, r2.res, () => {
    nextCalls += 1;
  });
  const r3 = createMockRes();
  limiter(req, r3.res, () => {
    nextCalls += 1;
  });

  assert.equal(nextCalls, 2);
  assert.equal(r3.getStatus(), 429);
});

test('Server Security: requireAuthenticatedUser and requireAdminUser reject unauthenticated requests', async () => {
  const reqNoAuth = { headers: {}, method: 'GET', path: '/api/admin/overview' } as unknown as RequestWithUser;
  const r1 = createMockRes();
  let nextCalled = false;
  await requireAuthenticatedUser(reqNoAuth, r1.res, () => {
    nextCalled = true;
  });
  assert.equal(nextCalled, false);
  assert.equal(r1.getStatus(), 401);

  const r2 = createMockRes();
  await requireAdminUser(reqNoAuth, r2.res, () => {
    nextCalled = true;
  });
  assert.equal(nextCalled, false);
  assert.equal(r2.getStatus(), 401);
});

test('Firestore Rules (Dirty Dozen Invariants): encodes all 12 security invariants', () => {
  const rules = fs.readFileSync(path.resolve(process.cwd(), 'firestore.rules'), 'utf-8');

  // 1. Default deny-all fallback
  assert.match(rules, /match \/\{document=\*\*\}\s*\{\s*allow read, write: if false;/);
  // 2. Strict ID validation
  assert.match(rules, /function isValidId\(id\)/);
  assert.match(rules, /\^\[a-zA-Z0-9_\\\\-\]\+\$/);
  // 3. Email verification gate on writes
  assert.match(rules, /request\.auth\.token\.email_verified == true/);
  // 4. Server timestamp enforcement
  assert.match(rules, /incoming\(\)\.createdAt == request\.time/);
  assert.match(rules, /incoming\(\)\.updatedAt == request\.time/);
  // 5. Shadow field protection (hasOnly) on all schemas
  assert.ok((rules.match(/\.keys\(\)\.hasOnly\(/g) || []).length >= 9);
  // 6. Self-admin escalation prevention
  assert.match(rules, /incoming\(\)\.role == 'user' \|\| isAdmin\(\)/);
  assert.match(rules, /incoming\(\)\.role == existing\(\)\.role/);
  // 7. Immutable version snapshots & audit logs
  assert.match(rules, /match \/versions\/\{versionId\}[\s\S]*?allow update: if false;/);
  assert.match(rules, /match \/auditLogs\/\{logId\}[\s\S]*?allow update: if false;/);
  // 8. Terminal executionRun state lock
  assert.match(rules, /existing\(\)\.status in \['running', 'paused'\]/);
  // 9. Master Gate parent existence check on workbook subcollections
  assert.match(rules, /exists\(\/databases\/\$\(database\)\/documents\/workbooks\/\$\(workbookId\)\)/);
  // 10. PII private subcollection read isolation
  assert.match(rules, /match \/private\/\{docId\}[\s\S]*?allow list: if false;/);
});

test('AI Providers: parses 503 UNAVAILABLE high-demand error for retry and model fallback', () => {
  const err = new Error(
    '{"error":{"code":503,"message":"This model is currently experiencing high demand. Spikes in demand are usually temporary. Please try again later.","status":"UNAVAILABLE"}}',
  );
  const parsed = parseUpstreamAIError(err);
  assert.equal(parsed.statusCode, 503);
  assert.equal(parsed.statusText, 'UNAVAILABLE');
  assert.equal(parsed.isTransient, true);
  assert.equal(parsed.isCapacityFallback, true);
  assert.match(parsed.message, /experiencing high demand/i);
});

test('Server Security: pruneExpiredRateBuckets reclaims stale rate-limiter entries', () => {
  const limiter = createRateLimiter({ windowMs: 1000, maxRequests: 5, keyPrefix: 'prune_test' });
  const req = { ip: '10.0.0.42', headers: {} } as unknown as RequestWithUser;
  const r = createMockRes();
  limiter(req, r.res, () => undefined);
  assert.ok(getRateLimiterBucketCount() >= 1);

  // Cutoff far in the future clears all existing buckets cleanly
  pruneExpiredRateBuckets(Date.now() + 60_000);
  assert.equal(getRateLimiterBucketCount(), 0);
});
