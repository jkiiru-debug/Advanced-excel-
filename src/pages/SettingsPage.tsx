import React, { useEffect, useState } from 'react';
import { Check, CreditCard, Moon, Server, Sun } from 'lucide-react';
import { useApp } from '../contexts/AppContext';
import { apiRequest } from '../utils/apiClient';
import type { SubscriptionPlanId } from '../types/excel';

interface PlanConfigItem {
  name: string;
  monthlyAiRequests: number;
  maxWorkbooks: number;
  maxStorageMb: number;
  maxBatchSize: number;
  maxRowsPerSheet: number;
}

export const SettingsPage: React.FC = () => {
  const {
    theme,
    toggleTheme,
    user,
    userProfile,
    cloudStatus,
    serverHealth,
    currentPlan,
    aiRequestsSession,
    addNotification,
  } = useApp();

  const [plans, setPlans] = useState<Record<SubscriptionPlanId, PlanConfigItem> | null>(null);

  useEffect(() => {
    apiRequest<{ plans: Record<SubscriptionPlanId, PlanConfigItem> }>('/api/plans')
      .then((res) => setPlans(res.plans))
      .catch(() => {});
  }, []);

  const activePlanLimits = plans?.[currentPlan];
  const aiUsed = (userProfile?.aiRequestsUsed || 0) + aiRequestsSession;

  return (
    <div className="space-y-6">
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        {/* Appearance & Account */}
        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-6 space-y-5">
          <h2 className="font-display text-base font-semibold text-slate-900 dark:text-slate-100">
            Workspace Preferences & Account
          </h2>

          <div className="flex items-center justify-between py-3 border-b border-slate-100 dark:border-slate-800">
            <div>
              <div className="text-sm font-medium text-slate-900 dark:text-slate-100">Interface Theme</div>
              <div className="text-xs text-slate-500">Switch between light and dark workspace contrast.</div>
            </div>
            <button
              type="button"
              onClick={toggleTheme}
              className="inline-flex items-center gap-2 px-3.5 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-800 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800"
            >
              {theme === 'dark' ? <Sun className="w-3.5 h-3.5" /> : <Moon className="w-3.5 h-3.5" />}
              <span className="capitalize">{theme} Mode</span>
            </button>
          </div>

          <div className="space-y-2 text-xs">
            <div className="flex justify-between py-1.5">
              <span className="text-slate-500">Authentication Status</span>
              <span className="font-medium text-slate-900 dark:text-slate-100">
                {user ? `Signed in (${user.email})` : 'Local Mode (Guest)'}
              </span>
            </div>
            <div className="flex justify-between py-1.5">
              <span className="text-slate-500">Email Verification</span>
              <span className="font-medium text-slate-900 dark:text-slate-100">
                {user ? (user.emailVerified ? 'Verified' : 'Pending Verification') : 'N/A'}
              </span>
            </div>
            <div className="flex justify-between py-1.5">
              <span className="text-slate-500">Firestore Cloud Status</span>
              <span className="font-medium text-slate-900 dark:text-slate-100">{cloudStatus.message}</span>
            </div>
          </div>
        </div>

        {/* Server-Side AI Provider Status (No API key input fields) */}
        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-6 space-y-4">
          <div className="flex items-center gap-2">
            <Server className="w-4 h-4 text-emerald-600" />
            <h2 className="font-display text-base font-semibold text-slate-900 dark:text-slate-100">
              AI Provider & Runtime Configuration
            </h2>
          </div>
          <p className="text-xs text-slate-500 dark:text-slate-400">
            All AI credentials are managed strictly on the server via environment variables and Secrets.
          </p>

          <div className="space-y-2.5 text-xs">
            <div className="p-3 rounded-lg bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800 flex items-center justify-between">
              <div>
                <div className="font-semibold text-slate-900 dark:text-slate-100">Google Gemini (Primary)</div>
                <div className="text-slate-500">Default: {serverHealth?.ai.defaultGeminiModel || 'gemini-4-hydrogen'}</div>
              </div>
              <span className={serverHealth?.ai.geminiConfigured ? 'text-emerald-600 font-medium' : 'text-amber-600 font-medium'}>
                {serverHealth?.ai.geminiConfigured ? 'Configured on Server' : 'Check Server Secret'}
              </span>
            </div>

            <div className="p-3 rounded-lg bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800 flex items-center justify-between">
              <div>
                <div className="font-semibold text-slate-900 dark:text-slate-100">OpenAI-Compatible (Optional)</div>
                <div className="text-slate-500">
                  {serverHealth?.ai.openaiCompatibleModel || 'Configured via OPENAI_COMPATIBLE_* env vars'}
                </div>
              </div>
              <span className="text-slate-500 font-medium">
                {serverHealth?.ai.openaiCompatibleConfigured ? 'Configured' : 'Not Configured'}
              </span>
            </div>

            {activePlanLimits && (
              <div className="pt-2 space-y-1.5">
                <div className="flex justify-between font-mono tabular-nums">
                  <span className="font-sans text-slate-500">Monthly AI Requests Used</span>
                  <span className="text-slate-900 dark:text-slate-100">
                    {aiUsed} / {activePlanLimits.monthlyAiRequests.toLocaleString()}
                  </span>
                </div>
                <div className="w-full h-2 bg-slate-100 dark:bg-slate-800 rounded-full overflow-hidden">
                  <div
                    className="h-full bg-emerald-600"
                    style={{
                      width: `${Math.min(100, (aiUsed / Math.max(activePlanLimits.monthlyAiRequests, 1)) * 100)}%`,
                    }}
                  />
                </div>
              </div>
            )}
          </div>
        </div>
      </div>

      {/* Subscription Architecture */}
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-6 space-y-5">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <h2 className="font-display text-lg font-semibold text-slate-900 dark:text-slate-100">
              Subscription Tiers & Usage Limits
            </h2>
            <p className="text-xs text-slate-500 dark:text-slate-400">
              Payment provider checkout is staged as an integration interface; live billing requires connecting a verified payment processor.
            </p>
          </div>
          <span className="inline-flex items-center gap-1.5 text-xs font-medium text-slate-600 dark:text-slate-300">
            <CreditCard className="w-4 h-4 text-emerald-600" />
            Active Tier: <strong className="capitalize">{currentPlan}</strong>
          </span>
        </div>

        {plans && (
          <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-4">
            {(Object.entries(plans) as [SubscriptionPlanId, PlanConfigItem][]).map(([id, tier]) => {
              const isCurrent = id === currentPlan;
              return (
                <div
                  key={id}
                  className={`p-5 rounded-xl border flex flex-col justify-between gap-4 ${
                    isCurrent
                      ? 'border-emerald-600 bg-emerald-50/30 dark:bg-emerald-950/20'
                      : 'border-slate-200 dark:border-slate-800'
                  }`}
                >
                  <div className="space-y-3">
                    <div className="flex items-center justify-between">
                      <h3 className="font-display font-semibold text-base text-slate-900 dark:text-slate-100">
                        {tier.name}
                      </h3>
                      {isCurrent && <Check className="w-4 h-4 text-emerald-600" />}
                    </div>

                    <ul className="space-y-1.5 text-xs text-slate-600 dark:text-slate-400 font-mono tabular-nums">
                      <li>{tier.monthlyAiRequests.toLocaleString()} AI requests / mo</li>
                      <li>{tier.maxWorkbooks.toLocaleString()} workbooks</li>
                      <li>{tier.maxStorageMb.toLocaleString()} MB cloud storage</li>
                      <li>{tier.maxBatchSize} max batch size</li>
                      <li>{tier.maxRowsPerSheet.toLocaleString()} rows / sheet</li>
                    </ul>
                  </div>

                  <button
                    type="button"
                    disabled={isCurrent}
                    onClick={() =>
                      addNotification({
                        title: 'Billing Provider Not Connected',
                        message: `Upgrade to ${tier.name} requires configuring Stripe or a verified payment webhook before charging.`,
                        type: 'info',
                      })
                    }
                    className={`w-full py-2 px-3 rounded-lg text-xs font-medium transition-colors ${
                      isCurrent
                        ? 'bg-slate-100 dark:bg-slate-800 text-slate-500 cursor-default'
                        : 'border border-slate-200 dark:border-slate-700 text-slate-800 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800'
                    }`}
                  >
                    {isCurrent ? 'Current Plan' : 'Configure Billing'}
                  </button>
                </div>
              );
            })}
          </div>
        )}
      </div>
    </div>
  );
};
