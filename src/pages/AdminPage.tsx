import React, { useEffect, useState } from 'react';
import { RefreshCw, ShieldCheck } from 'lucide-react';
import { apiRequest } from '../utils/apiClient';
import { useApp } from '../contexts/AppContext';

interface AdminOverviewResponse {
  adminEmail: string | null;
  uptimeSeconds: number;
  firebaseProjectId: string | null;
  memoryUsageMb: number;
  aiStatus: {
    geminiConfigured: boolean;
    defaultGeminiModel: string;
    openaiCompatibleConfigured: boolean;
    usage: {
      totalRequests: number;
      successfulRequests: number;
      failedRequests: number;
      promptTokens: number;
      outputTokens: number;
      lastError: string | null;
      lastErrorAt: string | null;
    };
  };
  recentServerAuditLogs: Array<{
    id: string;
    timestamp: string;
    method: string;
    path: string;
    statusCode: number;
    uid: string | null;
    durationMs: number;
    summary: string;
  }>;
}

export const AdminPage: React.FC = () => {
  const { isAdmin, user } = useApp();
  const [data, setData] = useState<AdminOverviewResponse | null>(null);
  const [error, setError] = useState('');
  const [loading, setLoading] = useState(false);

  const loadOverview = async () => {
    setLoading(true);
    setError('');
    try {
      const res = await apiRequest<AdminOverviewResponse>('/api/admin/overview');
      setData(res);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Unable to load administration telemetry.');
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    if (user && isAdmin) {
      loadOverview();
    }
  }, [user, isAdmin]);

  if (!user || !isAdmin) {
    return (
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-8 text-center space-y-2">
        <ShieldCheck className="w-8 h-8 text-rose-500 mx-auto" />
        <h2 className="font-display text-lg font-semibold text-slate-900 dark:text-slate-100">
          Administrator Access Required
        </h2>
        <p className="text-sm text-slate-500 dark:text-slate-400">
          This route is protected by server-side Firebase JWT and verified administrator role checks.
        </p>
      </div>
    );
  }

  return (
    <div className="space-y-6">
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-5 flex items-center justify-between gap-4">
        <div>
          <h2 className="font-display text-lg font-semibold text-slate-900 dark:text-slate-100">
            Enterprise Administration Console
          </h2>
          <p className="text-xs text-slate-500 dark:text-slate-400">
            Verified Admin: {data?.adminEmail || user.email} · Firebase Project: {data?.firebaseProjectId || 'Unconfigured'}
          </p>
        </div>
        <button
          type="button"
          onClick={loadOverview}
          disabled={loading}
          className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800"
        >
          <RefreshCw className={`w-3.5 h-3.5 ${loading ? 'animate-spin' : ''}`} />
          Refresh
        </button>
      </div>

      {error && (
        <div className="p-4 rounded-xl bg-rose-50 dark:bg-rose-950/30 border border-rose-200 dark:border-rose-900 text-xs text-rose-700 dark:text-rose-300">
          {error}
        </div>
      )}

      {data && (
        <>
          <div className="grid grid-cols-2 lg:grid-cols-4 gap-4 font-mono tabular-nums">
            <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-4">
              <div className="font-sans text-xs text-slate-500">Server Uptime</div>
              <div className="text-xl font-bold text-slate-900 dark:text-slate-100 mt-1">{data.uptimeSeconds}s</div>
              <div className="font-sans text-xs text-slate-500 mt-0.5">{data.memoryUsageMb} MB RSS</div>
            </div>
            <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-4">
              <div className="font-sans text-xs text-slate-500">AI Requests</div>
              <div className="text-xl font-bold text-slate-900 dark:text-slate-100 mt-1">
                {data.aiStatus.usage.totalRequests}
              </div>
              <div className="font-sans text-xs text-emerald-600 mt-0.5">
                {data.aiStatus.usage.successfulRequests} ok · {data.aiStatus.usage.failedRequests} err
              </div>
            </div>
            <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-4">
              <div className="font-sans text-xs text-slate-500">Prompt Tokens</div>
              <div className="text-xl font-bold text-slate-900 dark:text-slate-100 mt-1">
                {data.aiStatus.usage.promptTokens.toLocaleString()}
              </div>
              <div className="font-sans text-xs text-slate-500 mt-0.5">{data.aiStatus.defaultGeminiModel}</div>
            </div>
            <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-4">
              <div className="font-sans text-xs text-slate-500">Output Tokens</div>
              <div className="text-xl font-bold text-slate-900 dark:text-slate-100 mt-1">
                {data.aiStatus.usage.outputTokens.toLocaleString()}
              </div>
              <div className="font-sans text-xs text-slate-500 mt-0.5">
                {data.aiStatus.usage.lastError ? 'Recent error logged' : 'No recent AI errors'}
              </div>
            </div>
          </div>

          <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl overflow-hidden">
            <div className="px-5 py-4 border-b border-slate-200 dark:border-slate-800">
              <h3 className="font-display font-semibold text-base text-slate-900 dark:text-slate-100">
                Server Security & API Audit Stream
              </h3>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full text-left text-xs font-mono">
                <thead className="bg-slate-50 dark:bg-slate-950/60 text-slate-500 border-b border-slate-200 dark:border-slate-800">
                  <tr>
                    <th className="py-2.5 px-4">Timestamp</th>
                    <th className="py-2.5 px-3">Method / Path</th>
                    <th className="py-2.5 px-3 text-right">Status</th>
                    <th className="py-2.5 px-3 text-right">Latency</th>
                    <th className="py-2.5 px-4">Actor UID</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 dark:divide-slate-800 tabular-nums">
                  {data.recentServerAuditLogs.map((log) => (
                    <tr key={log.id} className="hover:bg-slate-50 dark:hover:bg-slate-800/40">
                      <td className="py-2 px-4 text-slate-500">{new Date(log.timestamp).toLocaleTimeString()}</td>
                      <td className="py-2 px-3 text-slate-900 dark:text-slate-100">
                        {log.method} {log.path}
                      </td>
                      <td
                        className={`py-2 px-3 text-right font-semibold ${
                          log.statusCode >= 400 ? 'text-rose-600' : 'text-emerald-600'
                        }`}
                      >
                        {log.statusCode}
                      </td>
                      <td className="py-2 px-3 text-right text-slate-500">{log.durationMs}ms</td>
                      <td className="py-2 px-4 text-slate-500">{log.uid || 'anonymous'}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </>
      )}
    </div>
  );
};
