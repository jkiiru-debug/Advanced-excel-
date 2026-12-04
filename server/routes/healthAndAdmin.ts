import express from 'express';
import type { Response } from 'express';
import { getAIProviderStatus } from '../aiProviders.ts';
import { loadFirebaseProjectConfig, PLAN_LIMITS, SERVER_CONFIG } from '../config.ts';
import {
  getRecentServerAuditLogs,
  requireAdminUser,
  type RequestWithUser,
} from '../security.ts';

const router = express.Router();
const serverStartedAt = Date.now();

router.get('/health', (_req: RequestWithUser, res: Response) => {
  const fb = loadFirebaseProjectConfig();
  const aiStatus = getAIProviderStatus();

  res.json({
    status: 'ok',
    uptimeSeconds: Math.floor((Date.now() - serverStartedAt) / 1000),
    firebase: {
      configured: Boolean(fb),
      projectId: fb?.projectId || null,
      firestoreDatabaseId: fb?.firestoreDatabaseId || null,
    },
    ai: aiStatus,
    limits: {
      maxUploadFileBytes: SERVER_CONFIG.maxUploadFileBytes,
      plans: PLAN_LIMITS,
    },
  });
});

router.get('/plans', (_req: RequestWithUser, res: Response) => {
  res.json({ plans: PLAN_LIMITS });
});

router.get('/admin/overview', requireAdminUser, (req: RequestWithUser, res: Response) => {
  const aiStatus = getAIProviderStatus();
  const fb = loadFirebaseProjectConfig();
  const auditLogs = getRecentServerAuditLogs();

  res.json({
    adminEmail: req.authUser?.email || null,
    uptimeSeconds: Math.floor((Date.now() - serverStartedAt) / 1000),
    firebaseProjectId: fb?.projectId || null,
    aiStatus,
    plans: PLAN_LIMITS,
    recentServerAuditLogs: auditLogs.slice(0, 60),
    memoryUsageMb: Math.round((process.memoryUsage().rss / 1024 / 1024) * 10) / 10,
  });
});

export default router;
