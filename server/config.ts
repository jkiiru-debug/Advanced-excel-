import fs from 'node:fs';
import path from 'node:path';

export interface PlanLimits {
  name: string;
  monthlyAiRequests: number;
  maxWorkbooks: number;
  maxStorageMb: number;
  maxBatchSize: number;
  maxRowsPerSheet: number;
  automationEnabled: boolean;
  advancedAnalyticsEnabled: boolean;
}

export const PLAN_LIMITS: Record<'free' | 'professional' | 'business' | 'enterprise', PlanLimits> = {
  free: {
    name: 'Free',
    monthlyAiRequests: 100,
    maxWorkbooks: 10,
    maxStorageMb: 25,
    maxBatchSize: 25,
    maxRowsPerSheet: 5000,
    automationEnabled: true,
    advancedAnalyticsEnabled: true,
  },
  professional: {
    name: 'Professional',
    monthlyAiRequests: 2500,
    maxWorkbooks: 150,
    maxStorageMb: 500,
    maxBatchSize: 100,
    maxRowsPerSheet: 25000,
    automationEnabled: true,
    advancedAnalyticsEnabled: true,
  },
  business: {
    name: 'Business',
    monthlyAiRequests: 15000,
    maxWorkbooks: 1000,
    maxStorageMb: 5000,
    maxBatchSize: 250,
    maxRowsPerSheet: 100000,
    automationEnabled: true,
    advancedAnalyticsEnabled: true,
  },
  enterprise: {
    name: 'Enterprise',
    monthlyAiRequests: 100000,
    maxWorkbooks: 10000,
    maxStorageMb: 50000,
    maxBatchSize: 500,
    maxRowsPerSheet: 250000,
    automationEnabled: true,
    advancedAnalyticsEnabled: true,
  },
};

export interface FirebasePublicConfig {
  projectId: string;
  firestoreDatabaseId?: string;
}

export function loadFirebaseProjectConfig(): FirebasePublicConfig | null {
  try {
    const configPath = path.resolve(process.cwd(), 'firebase-applet-config.json');
    if (!fs.existsSync(configPath)) return null;
    const raw = fs.readFileSync(configPath, 'utf-8');
    const parsed = JSON.parse(raw) as { projectId?: string; firestoreDatabaseId?: string };
    if (!parsed.projectId || parsed.projectId === 'remixed-project-id') return null;
    return {
      projectId: parsed.projectId,
      firestoreDatabaseId: parsed.firestoreDatabaseId,
    };
  } catch {
    return null;
  }
}

export const SERVER_CONFIG = {
  port: Number(process.env.PORT || 3000),
  maxJsonBodyBytes: '10mb',
  maxUploadFileBytes: 15 * 1024 * 1024,
  adminBootstrapEmail: 'mbogokiiru@gmail.com',
  defaultGeminiModel: 'gemini-4-hydrogen',
  allowedGeminiModels: ['gemini-4-hydrogen', 'gemini-3.1-flash-lite'] as const,
  aiTimeoutMs: 55000,
  aiMaxRetries: 3,
};
