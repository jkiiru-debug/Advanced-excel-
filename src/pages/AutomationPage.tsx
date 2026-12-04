import React, { useState } from 'react';
import { AlertTriangle, CheckSquare, Copy, Cpu, Loader2, Save } from 'lucide-react';
import { useApp } from '../contexts/AppContext';
import type { AutomationScriptRecord } from '../types/excel';
import { apiRequest } from '../utils/apiClient';

interface GeneratedAutomationResponse {
  title: string;
  scriptCode: string;
  explanation: string;
  securityWarnings: string[];
  reviewChecklist: string[];
  executionRequirements: string;
}

const AUTOMATION_TEMPLATES = [
  {
    name: 'Monthly Close Consolidation',
    platform: 'office-scripts' as const,
    goal: 'Loop through all monthly ledger worksheets, validate total debits equal credits, and write an Executive Summary sheet.',
  },
  {
    name: 'Duplicate & Whitespace Cleanup Macro',
    platform: 'vba' as const,
    goal: 'Trim leading/trailing spaces on all text cells in the active sheet, highlight empty required IDs, and deduplicate rows.',
  },
  {
    name: 'CSV Ledger Normalization Query',
    platform: 'power-query' as const,
    goal: 'Load transaction columns, enforce ISO date parsing, filter out null amounts, and group revenue by Region and Quarter.',
  },
];

export const AutomationPage: React.FC = () => {
  const { activeWorkbook, automations, saveAutomationRecord, aiProvider, aiModel, incrementAiUsage, addNotification } = useApp();

  const [targetPlatform, setTargetPlatform] = useState<'office-scripts' | 'vba' | 'power-query' | 'formula-pipeline'>('office-scripts');
  const [goal, setGoal] = useState(AUTOMATION_TEMPLATES[0].goal);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState('');
  const [generated, setGenerated] = useState<GeneratedAutomationResponse | null>(null);
  const [reviewedChecked, setReviewedChecked] = useState(false);

  const handleGenerate = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!goal.trim()) return;
    setLoading(true);
    setError('');
    setReviewedChecked(false);

    try {
      const workbookSummary = `Workbook: ${activeWorkbook.name}\nSheets: ${activeWorkbook.sheets
        .map((s) => `${s.name} (${JSON.stringify(s.rows[0] || [])})`)
        .join('; ')}`;

      const res = await apiRequest<GeneratedAutomationResponse>('/api/ai/automation-script', {
        method: 'POST',
        body: { goal, targetPlatform, workbookSummary, provider: aiProvider, model: aiModel },
      });

      setGenerated(res);
      incrementAiUsage();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Automation script generation failed.');
    } finally {
      setLoading(false);
    }
  };

  const handleSaveAutomation = async () => {
    if (!generated) return;
    const now = new Date().toISOString();
    const record: AutomationScriptRecord = {
      id: `auto_${Date.now()}`,
      name: generated.title,
      targetPlatform,
      description: goal,
      scriptCode: generated.scriptCode,
      explanation: generated.explanation,
      securityWarnings: generated.securityWarnings,
      reviewChecklist: generated.reviewChecklist,
      executionRequirements: generated.executionRequirements,
      isReviewed: reviewedChecked,
      createdAt: now,
      updatedAt: now,
    };
    try {
      await saveAutomationRecord(record);
      addNotification({
        title: 'Automation Saved',
        message: `Saved "${record.name}" to workspace automations.`,
        type: 'success',
      });
    } catch (err) {
      addNotification({
        title: 'Save Failed',
        message: err instanceof Error ? err.message : 'Could not save automation script.',
        type: 'error',
      });
    }
  };

  return (
    <div className="space-y-6">
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-6 space-y-5">
        <div>
          <h2 className="font-display text-lg font-semibold text-slate-900 dark:text-slate-100">
            Spreadsheet Automation Centre
          </h2>
          <p className="text-sm text-slate-500 dark:text-slate-400">
            Generate reviewable Office Scripts, Excel VBA macros, or Power Query M pipelines. Generated scripts are never executed on the server.
          </p>
        </div>

        <div className="flex flex-wrap gap-1.5 p-1 bg-slate-100 dark:bg-slate-950 rounded-lg w-fit">
          {(
            [
              ['office-scripts', 'Office Scripts (TS)'],
              ['vba', 'Excel VBA'],
              ['power-query', 'Power Query M'],
              ['formula-pipeline', 'Formula Pipeline'],
            ] as const
          ).map(([id, label]) => (
            <button
              key={id}
              type="button"
              onClick={() => setTargetPlatform(id)}
              className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors ${
                targetPlatform === id
                  ? 'bg-white dark:bg-slate-800 text-slate-900 dark:text-slate-100 shadow-xs'
                  : 'text-slate-600 dark:text-slate-400'
              }`}
            >
              {label}
            </button>
          ))}
        </div>

        <form onSubmit={handleGenerate} className="space-y-3">
          <textarea
            rows={3}
            value={goal}
            onChange={(e) => setGoal(e.target.value)}
            placeholder="Describe the repetitive spreadsheet workflow, report schedule, or transformation..."
            className="w-full p-3 text-sm rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
          />
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap gap-2">
              {AUTOMATION_TEMPLATES.map((tpl) => (
                <button
                  key={tpl.name}
                  type="button"
                  onClick={() => {
                    setTargetPlatform(tpl.platform);
                    setGoal(tpl.goal);
                  }}
                  className="text-xs px-2.5 py-1 rounded-md border border-slate-200 dark:border-slate-800 hover:bg-slate-50 dark:hover:bg-slate-800 text-slate-600 dark:text-slate-300"
                >
                  {tpl.name}
                </button>
              ))}
            </div>

            <button
              type="submit"
              disabled={loading || !goal.trim()}
              className="inline-flex items-center gap-2 px-4 py-2 rounded-lg bg-emerald-600 text-white text-sm font-medium hover:bg-emerald-700 disabled:opacity-50"
            >
              {loading ? <Loader2 className="w-4 h-4 animate-spin" /> : <Cpu className="w-4 h-4" />}
              {loading ? 'Generating Code...' : 'Generate Automation Script'}
            </button>
          </div>
        </form>

        {error && (
          <div className="p-3 rounded-lg bg-rose-50 dark:bg-rose-950/30 border border-rose-200 dark:border-rose-900 text-xs text-rose-700 dark:text-rose-300">
            {error}
          </div>
        )}
      </div>

      {generated && (
        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-6 space-y-5">
          <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 dark:border-slate-800 pb-4">
            <div>
              <div className="text-xs text-amber-600 dark:text-amber-400 font-medium">
                Generated Code — Requires Human Review Before Execution
              </div>
              <h3 className="font-display text-lg font-semibold text-slate-900 dark:text-slate-100 mt-0.5">
                {generated.title}
              </h3>
            </div>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => navigator.clipboard?.writeText(generated.scriptCode)}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200"
              >
                <Copy className="w-3.5 h-3.5" />
                Copy Script
              </button>
              <button
                type="button"
                onClick={handleSaveAutomation}
                disabled={!reviewedChecked}
                title={reviewedChecked ? 'Save automation' : 'Confirm security review checkbox first'}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-emerald-600 text-white text-xs font-medium hover:bg-emerald-700 disabled:opacity-45"
              >
                <Save className="w-3.5 h-3.5" />
                Save Automation
              </button>
            </div>
          </div>

          <div className="p-4 rounded-xl bg-amber-50/70 dark:bg-amber-950/20 border border-amber-200 dark:border-amber-900 space-y-2 text-xs">
            <div className="flex items-center gap-2 font-semibold text-amber-800 dark:text-amber-300">
              <AlertTriangle className="w-4 h-4 shrink-0" />
              <span>Security & Dependency Notice ({generated.executionRequirements})</span>
            </div>
            <ul className="list-disc pl-5 text-amber-900 dark:text-amber-200 space-y-1">
              {generated.securityWarnings.map((w, i) => <li key={i}>{w}</li>)}
            </ul>
          </div>

          <pre className="p-4 rounded-xl bg-slate-950 text-slate-100 font-mono text-xs overflow-x-auto max-h-96">
            {generated.scriptCode}
          </pre>

          <div className="grid grid-cols-1 md:grid-cols-2 gap-4 text-xs">
            <div className="space-y-1.5">
              <div className="font-semibold text-slate-900 dark:text-slate-100">How It Works</div>
              <p className="text-slate-600 dark:text-slate-400 leading-relaxed">{generated.explanation}</p>
            </div>
            <div className="space-y-2">
              <div className="font-semibold text-slate-900 dark:text-slate-100">Pre-Execution Review Checklist</div>
              <ul className="space-y-1 text-slate-600 dark:text-slate-400">
                {generated.reviewChecklist.map((item, i) => (
                  <li key={i} className="flex items-start gap-2">
                    <CheckSquare className="w-3.5 h-3.5 text-emerald-600 shrink-0 mt-0.5" />
                    <span>{item}</span>
                  </li>
                ))}
              </ul>
              <label className="flex items-center gap-2 pt-2 font-medium text-slate-800 dark:text-slate-200 cursor-pointer">
                <input
                  type="checkbox"
                  checked={reviewedChecked}
                  onChange={(e) => setReviewedChecked(e.target.checked)}
                  className="rounded border-slate-300 text-emerald-600"
                />
                I have reviewed the generated script and security warnings
              </label>
            </div>
          </div>
        </div>
      )}

      {automations.length > 0 && (
        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-5 space-y-3">
          <h3 className="font-display font-semibold text-base text-slate-900 dark:text-slate-100">
            Saved Automation Library ({automations.length})
          </h3>
          <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
            {automations.map((a) => (
              <div key={a.id} className="p-3.5 rounded-lg border border-slate-200 dark:border-slate-800 space-y-1">
                <div className="flex items-center justify-between text-xs">
                  <span className="font-semibold text-slate-900 dark:text-slate-100">{a.name}</span>
                  <span className="font-mono text-slate-500">{a.targetPlatform}</span>
                </div>
                <p className="text-xs text-slate-500 dark:text-slate-400 line-clamp-2">{a.description}</p>
              </div>
            ))}
          </div>
        </div>
      )}
    </div>
  );
};
