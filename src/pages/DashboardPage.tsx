import React, { useMemo } from 'react';
import {
  Activity,
  ArrowRight,
  BarChart3,
  Bot,
  CheckCircle2,
  FileSpreadsheet,
  FolderKanban,
  FunctionSquare,
} from 'lucide-react';
import { useApp } from '../contexts/AppContext';
import { evaluateWorkbook } from '../utils/formulaEngine';
import { WORKBOOK_PRESETS } from '../utils/presets';
import { TOTAL_10K_QUESTIONS } from '../data/questionBank10k';

export const DashboardPage: React.FC = () => {
  const {
    setActivePage,
    workbooks,
    activeWorkbook,
    openWorkbookById,
    setActiveWorkbook,
    executionRuns,
    aiRequestsSession,
    cloudStatus,
    user,
    currentPlan,
    userProfile,
  } = useApp();

  const evalSummary = useMemo(() => evaluateWorkbook(activeWorkbook.sheets), [activeWorkbook.sheets]);

  const totalFormulasAcrossWorkbooks = useMemo(
    () =>
      workbooks.reduce((acc, wb) => {
        let count = 0;
        for (const s of wb.sheets) {
          for (const r of s.rows) {
            for (const c of r) {
              if (typeof c === 'string' && c.startsWith('=')) count += 1;
            }
          }
        }
        return acc + count;
      }, 0),
    [workbooks],
  );

  return (
    <div className="space-y-6">
      {/* Executive Welcome Header */}
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-6 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
        <div className="space-y-1.5 max-w-2xl">
          <div className="flex items-center gap-2 text-xs text-slate-500 dark:text-slate-400">
            <span>{user ? `Signed in as ${user.displayName || user.email}` : 'Local Development Workspace'}</span>
            <span aria-hidden="true">·</span>
            <span>{cloudStatus.connected ? 'Firestore Connected' : 'Local Persistence Active'}</span>
            <span aria-hidden="true">·</span>
            <span className="capitalize">{currentPlan} Tier</span>
          </div>
          <h2 className="font-display text-2xl font-bold text-slate-900 dark:text-slate-100">
            Enterprise AI Spreadsheet Workspace
          </h2>
          <p className="text-sm text-slate-600 dark:text-slate-400">
            Design multi-sheet financial and operational workbooks, verify formulas against HyperFormula, clean datasets non-destructively, and run the 10,000-question assessment suite.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2.5 shrink-0">
          <button
            type="button"
            onClick={() => setActivePage('assistant')}
            className="inline-flex items-center gap-2 px-4 py-2 rounded-lg bg-emerald-600 text-white text-sm font-medium hover:bg-emerald-700 transition-colors whitespace-nowrap"
          >
            <Bot className="w-4 h-4" />
            Generate with AI
          </button>
          <button
            type="button"
            onClick={() => setActivePage('editor')}
            className="inline-flex items-center gap-2 px-4 py-2 rounded-lg border border-slate-200 dark:border-slate-700 text-slate-800 dark:text-slate-100 text-sm font-medium hover:bg-slate-50 dark:hover:bg-slate-800 transition-colors whitespace-nowrap"
          >
            <FileSpreadsheet className="w-4 h-4" />
            Open Workbook Editor
          </button>
        </div>
      </div>

      {/* KPI Summary Cards */}
      <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-4">
        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-5 space-y-2">
          <div className="flex items-center justify-between text-xs font-medium text-slate-500 dark:text-slate-400">
            <span>Workspace Workbooks</span>
            <FolderKanban className="w-4 h-4 text-emerald-600 dark:text-emerald-400" />
          </div>
          <div className="text-2xl font-bold font-mono tabular-nums text-slate-900 dark:text-slate-100">
            {workbooks.length}
          </div>
          <p className="text-xs text-slate-500 dark:text-slate-400">
            {totalFormulasAcrossWorkbooks} formulas across all sheets
          </p>
        </div>

        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-5 space-y-2">
          <div className="flex items-center justify-between text-xs font-medium text-slate-500 dark:text-slate-400">
            <span>Active Workbook Engine</span>
            <CheckCircle2 className="w-4 h-4 text-emerald-600 dark:text-emerald-400" />
          </div>
          <div className="text-2xl font-bold font-mono tabular-nums text-slate-900 dark:text-slate-100">
            {evalSummary.verifiedCount} / {evalSummary.totalFormulas}
          </div>
          <p className="text-xs text-slate-500 dark:text-slate-400">
            Verified formulas in {activeWorkbook.name}
          </p>
        </div>

        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-5 space-y-2">
          <div className="flex items-center justify-between text-xs font-medium text-slate-500 dark:text-slate-400">
            <span>10K Assessment Bank</span>
            <Activity className="w-4 h-4 text-sky-600 dark:text-sky-400" />
          </div>
          <div className="text-2xl font-bold font-mono tabular-nums text-slate-900 dark:text-slate-100">
            {TOTAL_10K_QUESTIONS.toLocaleString()}
          </div>
          <p className="text-xs text-slate-500 dark:text-slate-400">
            {executionRuns.length} recorded engine run(s)
          </p>
        </div>

        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-5 space-y-2">
          <div className="flex items-center justify-between text-xs font-medium text-slate-500 dark:text-slate-400">
            <span>AI Requests (Session)</span>
            <FunctionSquare className="w-4 h-4 text-amber-600 dark:text-amber-400" />
          </div>
          <div className="text-2xl font-bold font-mono tabular-nums text-slate-900 dark:text-slate-100">
            {(userProfile?.aiRequestsUsed || 0) + aiRequestsSession}
          </div>
          <p className="text-xs text-slate-500 dark:text-slate-400">
            Gemini primary server-side pipeline
          </p>
        </div>
      </div>

      {/* Main Two-Column Grid: Recent Workbooks + Quick Modules */}
      <div className="grid grid-cols-1 xl:grid-cols-3 gap-6">
        <div className="xl:col-span-2 bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl overflow-hidden">
          <div className="px-5 py-4 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between">
            <h3 className="font-display font-semibold text-base text-slate-900 dark:text-slate-100">
              Recent Workbooks
            </h3>
            <button
              type="button"
              onClick={() => setActivePage('workbooks')}
              className="text-xs font-medium text-emerald-600 dark:text-emerald-400 hover:underline inline-flex items-center gap-1"
            >
              Manage all
              <ArrowRight className="w-3.5 h-3.5" />
            </button>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-left text-sm">
              <thead className="bg-slate-50 dark:bg-slate-950/60 text-xs text-slate-500 dark:text-slate-400 border-b border-slate-200 dark:border-slate-800">
                <tr>
                  <th className="py-2.5 px-5 font-medium">Workbook</th>
                  <th className="py-2.5 px-4 font-medium">Folder</th>
                  <th className="py-2.5 px-4 font-medium text-right">Sheets</th>
                  <th className="py-2.5 px-4 font-medium text-right">Version</th>
                  <th className="py-2.5 px-5 font-medium text-right">Action</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                {workbooks.slice(0, 6).map((wb) => (
                  <tr key={wb.id} className="hover:bg-slate-50 dark:hover:bg-slate-800/40">
                    <td className="py-3 px-5 font-medium text-slate-900 dark:text-slate-100">
                      {wb.name}
                    </td>
                    <td className="py-3 px-4 text-xs text-slate-500 dark:text-slate-400">{wb.folder}</td>
                    <td className="py-3 px-4 text-right font-mono tabular-nums text-xs text-slate-600 dark:text-slate-300">
                      {wb.sheets.length}
                    </td>
                    <td className="py-3 px-4 text-right font-mono tabular-nums text-xs text-slate-600 dark:text-slate-300">
                      v{wb.versionCount}
                    </td>
                    <td className="py-3 px-5 text-right">
                      <button
                        type="button"
                        onClick={() => {
                          openWorkbookById(wb.id);
                          setActivePage('editor');
                        }}
                        className="text-xs font-medium text-emerald-600 dark:text-emerald-400 hover:underline"
                      >
                        Open
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>

        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-5 space-y-4">
          <h3 className="font-display font-semibold text-base text-slate-900 dark:text-slate-100">
            Quick Launch Templates
          </h3>
          <div className="space-y-2.5">
            {WORKBOOK_PRESETS.slice(0, 4).map((preset) => (
              <button
                key={preset.id}
                type="button"
                onClick={() => {
                  const wb = preset.buildWorkbook(user?.uid || 'local_user');
                  setActiveWorkbook(wb, false);
                  setActivePage('editor');
                }}
                className="w-full text-left p-3 rounded-lg border border-slate-200 dark:border-slate-800 hover:border-emerald-500/60 hover:bg-slate-50 dark:hover:bg-slate-800/50 transition-colors space-y-1"
              >
                <div className="text-sm font-medium text-slate-900 dark:text-slate-100">
                  {preset.name}
                </div>
                <div className="text-xs text-slate-500 dark:text-slate-400 flex items-center gap-2">
                  <span>{preset.category}</span>
                  <span aria-hidden="true">·</span>
                  <span>{preset.sheetCount} sheet(s)</span>
                  <span aria-hidden="true">·</span>
                  <span>{preset.formulaCount} formulas</span>
                </div>
              </button>
            ))}
          </div>

          <div className="pt-2 border-t border-slate-200 dark:border-slate-800 flex items-center justify-between">
            <button
              type="button"
              onClick={() => setActivePage('analytics')}
              className="inline-flex items-center gap-1.5 text-xs font-medium text-slate-700 dark:text-slate-300 hover:text-emerald-600"
            >
              <BarChart3 className="w-3.5 h-3.5" />
              Analyze Active Workbook
            </button>
            <button
              type="button"
              onClick={() => setActivePage('templates')}
              className="text-xs font-medium text-emerald-600 dark:text-emerald-400 hover:underline"
            >
              All Templates
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
