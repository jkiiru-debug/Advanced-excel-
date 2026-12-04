import React, { useState } from 'react';
import { Activity, ArrowRight, Play, Trash2 } from 'lucide-react';
import { useApp } from '../contexts/AppContext';
import { summarizeExecutionSession } from '../services/ExecutionAuditService';

export const HistoryPage: React.FC = () => {
  const {
    executionRuns,
    stepSessions,
    openStepSessionReplay,
    removeStepSession,
    setActivePage,
  } = useApp();
  const [statusFilter, setStatusFilter] = useState<string>('all');

  const filtered =
    statusFilter === 'all'
      ? executionRuns
      : executionRuns.filter((r) => r.status === statusFilter);

  return (
    <div className="space-y-6">
      {/* Saved Step-by-Step Autonomous Tutor Sessions */}
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl overflow-hidden">
        <div className="px-5 py-4 border-b border-slate-200 dark:border-slate-800 flex flex-wrap items-center justify-between gap-3">
          <div>
            <h2 className="font-display text-lg font-semibold text-slate-900 dark:text-slate-100">
              Step-by-Step Solver Sessions
            </h2>
            <p className="text-xs text-slate-500 dark:text-slate-400">
              Saved autonomous cell-by-cell walkthroughs ready for instant replay and inspection.
            </p>
          </div>
          <button
            type="button"
            onClick={() => setActivePage('assistant')}
            className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-lg bg-emerald-600 text-white text-xs font-medium hover:bg-emerald-700"
          >
            New Step-by-Step Session
            <ArrowRight className="w-3.5 h-3.5" />
          </button>
        </div>

        {stepSessions.length === 0 ? (
          <div className="p-8 text-center text-xs text-slate-500 dark:text-slate-400">
            No saved Step-by-Step Solver sessions yet. Solve any Excel question in the AI Assistant to save and replay it here.
          </div>
        ) : (
          <div className="divide-y divide-slate-100 dark:divide-slate-800">
            {stepSessions.map((session) => {
              const summary = summarizeExecutionSession(session.records);
              return (
                <div
                  key={session.id}
                  className="px-5 py-3.5 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 hover:bg-slate-50 dark:hover:bg-slate-800/40"
                >
                  <div className="min-w-0 space-y-1">
                    <div className="font-medium text-sm text-slate-900 dark:text-slate-100 truncate">
                      {session.plan.title}
                    </div>
                    <div className="text-xs text-slate-500 dark:text-slate-400 truncate">
                      {session.question}
                    </div>
                    <div className="flex flex-wrap items-center gap-2 text-[11px] font-mono text-slate-500 dark:text-slate-400 tabular-nums">
                      <span className="capitalize text-emerald-700 dark:text-emerald-300 font-semibold">
                        {session.status}
                      </span>
                      <span aria-hidden="true">·</span>
                      <span>
                        {summary.completed}/{summary.total} steps
                      </span>
                      <span aria-hidden="true">·</span>
                      <span>
                        {summary.verifiedFormulaCount}/{summary.formulaCount} verified formulas
                      </span>
                      <span aria-hidden="true">·</span>
                      <span>{new Date(session.updatedAt).toLocaleString()}</span>
                    </div>
                  </div>

                  <div className="flex items-center gap-2 shrink-0">
                    <button
                      type="button"
                      onClick={() => openStepSessionReplay(session)}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-emerald-600 text-white text-xs font-medium hover:bg-emerald-700"
                    >
                      <Play className="w-3.5 h-3.5" />
                      Replay Step-by-Step
                    </button>
                    <button
                      type="button"
                      onClick={() => removeStepSession(session.id)}
                      title="Delete saved session"
                      className="p-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-slate-400 hover:text-rose-600 dark:hover:text-rose-400"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </div>

      {/* Existing 10K Sequential & Batch Execution Run History */}
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-5 flex flex-wrap items-center justify-between gap-4">
        <div>
          <h2 className="font-display text-lg font-semibold text-slate-900 dark:text-slate-100">
            Execution Run History
          </h2>
          <p className="text-xs text-slate-500 dark:text-slate-400">
            Audit trail of sequential 10,000-question batch runs, autonomous sessions, and completion telemetry.
          </p>
        </div>

        <div className="flex items-center gap-1 p-1 bg-slate-100 dark:bg-slate-950 rounded-lg">
          {['all', 'completed', 'paused', 'stopped', 'running'].map((st) => (
            <button
              key={st}
              type="button"
              onClick={() => setStatusFilter(st)}
              className={`px-3 py-1 text-xs font-medium rounded-md capitalize transition-colors ${
                statusFilter === st
                  ? 'bg-white dark:bg-slate-800 text-slate-900 dark:text-slate-100 shadow-xs'
                  : 'text-slate-600 dark:text-slate-400'
              }`}
            >
              {st}
            </button>
          ))}
        </div>
      </div>

      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl overflow-hidden">
        {filtered.length === 0 ? (
          <div className="p-10 text-center space-y-3">
            <Activity className="w-8 h-8 text-slate-300 dark:text-slate-700 mx-auto" />
            <p className="text-sm text-slate-500 dark:text-slate-400">
              No execution runs recorded yet. Launch the 10K Sequential Engine to track runs here.
            </p>
            <button
              type="button"
              onClick={() => setActivePage('engine-10k')}
              className="inline-flex items-center gap-1.5 px-4 py-2 rounded-lg bg-emerald-600 text-white text-xs font-medium hover:bg-emerald-700"
            >
              Open 10K Engine
              <ArrowRight className="w-3.5 h-3.5" />
            </button>
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-left text-xs">
              <thead className="bg-slate-50 dark:bg-slate-950/60 text-slate-500 border-b border-slate-200 dark:border-slate-800">
                <tr>
                  <th className="py-2.5 px-4">Run ID</th>
                  <th className="py-2.5 px-3">Mode</th>
                  <th className="py-2.5 px-3">Status</th>
                  <th className="py-2.5 px-3 text-right">Completed</th>
                  <th className="py-2.5 px-3 text-right">Failed</th>
                  <th className="py-2.5 px-3 text-right">Duration</th>
                  <th className="py-2.5 px-4 text-right">Updated</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 dark:divide-slate-800 font-mono tabular-nums">
                {filtered.map((run) => (
                  <tr key={run.id} className="hover:bg-slate-50 dark:hover:bg-slate-800/40">
                    <td className="py-2.5 px-4 text-slate-900 dark:text-slate-100">{run.id}</td>
                    <td className="py-2.5 px-3 font-sans text-slate-600 dark:text-slate-400">{run.mode}</td>
                    <td className="py-2.5 px-3 font-sans capitalize font-medium text-slate-800 dark:text-slate-200">
                      {run.status}
                    </td>
                    <td className="py-2.5 px-3 text-right text-emerald-600">
                      {run.completedQuestions.toLocaleString()} / {run.totalQuestions.toLocaleString()}
                    </td>
                    <td className="py-2.5 px-3 text-right text-rose-600">{run.failedQuestions}</td>
                    <td className="py-2.5 px-3 text-right">{(run.durationMs / 1000).toFixed(1)}s</td>
                    <td className="py-2.5 px-4 text-right font-sans text-slate-500">
                      {new Date(run.updatedAt).toLocaleString()}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
};
