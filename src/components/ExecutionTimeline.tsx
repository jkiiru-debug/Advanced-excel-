import React, { useState } from 'react';
import {
  AlertCircle,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  CircleDot,
  Clock,
  Download,
  FileSpreadsheet,
  RotateCcw,
} from 'lucide-react';
import type { ExecutedCellRecord, StepExecutionPlan, WorkbookModel } from '../types/excel';
import {
  exportStepAuditToCsv,
  exportStepAuditToXlsx,
  summarizeExecutionSession,
} from '../services/ExecutionAuditService';

interface ExecutionTimelineProps {
  plan: StepExecutionPlan;
  records: ExecutedCellRecord[];
  activeIndex: number;
  inspectedRecordId: string | null;
  elapsedMs: number;
  workbook: WorkbookModel;
  onInspectRecord: (record: ExecutedCellRecord) => void;
  onReplay: () => void;
  onOpenInEditor: () => void;
}

export const ExecutionTimeline: React.FC<ExecutionTimelineProps> = ({
  plan,
  records,
  activeIndex,
  inspectedRecordId,
  elapsedMs,
  workbook,
  onInspectRecord,
  onReplay,
  onOpenInEditor,
}) => {
  const [showInterpretationDetails, setShowInterpretationDetails] = useState(true);
  const [statusFilter, setStatusFilter] = useState<'all' | 'completed' | 'pending' | 'failed'>('all');

  const summary = summarizeExecutionSession(records);
  const activeOp = records[activeIndex] || records[records.length - 1];

  const filteredRecords =
    statusFilter === 'all' ? records : records.filter((r) => r.status === statusFilter);

  return (
    <div className="space-y-4">
      {/* Execution Dashboard Overview */}
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-5 space-y-4">
        <div className="flex flex-col lg:flex-row lg:items-start lg:justify-between gap-4">
          <div className="space-y-1.5 min-w-0 flex-1">
            <div className="flex items-center gap-2">
              <h3 className="font-display text-base font-semibold text-slate-900 dark:text-slate-100 truncate">
                {plan.title}
              </h3>
              <button
                type="button"
                onClick={() => setShowInterpretationDetails((v) => !v)}
                className="inline-flex items-center gap-1 text-xs font-medium text-emerald-700 dark:text-emerald-300 hover:underline shrink-0"
              >
                {showInterpretationDetails ? 'Hide Plan' : 'Show Plan'}
                {showInterpretationDetails ? (
                  <ChevronUp className="w-3.5 h-3.5" />
                ) : (
                  <ChevronDown className="w-3.5 h-3.5" />
                )}
              </button>
            </div>
            <p className="text-xs text-slate-600 dark:text-slate-400">
              {plan.interpretation.taskSummary}
            </p>
            <div className="flex flex-wrap items-center gap-2 text-xs text-slate-500 dark:text-slate-400 font-mono tabular-nums pt-0.5">
              <span>
                Active: {activeOp ? `${activeOp.sheetName}!${activeOp.cellRef}` : 'None'}
              </span>
              <span aria-hidden="true">·</span>
              <span>
                {summary.completed} / {summary.total} completed
              </span>
              <span aria-hidden="true">·</span>
              <span>
                {summary.verifiedFormulaCount} / {summary.formulaCount} verified formulas
              </span>
              {summary.failed > 0 && (
                <>
                  <span aria-hidden="true">·</span>
                  <span className="text-rose-600 dark:text-rose-400">
                    {summary.failed} failed
                  </span>
                </>
              )}
              <span aria-hidden="true">·</span>
              <span>{(elapsedMs / 1000).toFixed(1)}s elapsed</span>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={onReplay}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              Replay Session
            </button>
            <button
              type="button"
              onClick={() => exportStepAuditToXlsx(workbook, records)}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800"
            >
              <Download className="w-3.5 h-3.5" />
              Export Working-Out (.xlsx)
            </button>
            <button
              type="button"
              onClick={() => exportStepAuditToCsv(plan, records)}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800"
            >
              Audit CSV
            </button>
            <button
              type="button"
              onClick={onOpenInEditor}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-emerald-600 text-white text-xs font-medium hover:bg-emerald-700"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              Open in Editor
            </button>
          </div>
        </div>

        {/* Progress Bar */}
        <div className="space-y-1">
          <div className="w-full h-2 rounded-full bg-slate-100 dark:bg-slate-800 overflow-hidden">
            <div
              className="h-full bg-emerald-600 transition-all duration-300"
              style={{ width: `${summary.progressPercent}%` }}
            />
          </div>
          <div className="flex items-center justify-between text-[11px] font-mono text-slate-500 dark:text-slate-400 tabular-nums">
            <span>
              Progress: {summary.progressPercent}% ({summary.pending} pending)
            </span>
            <span>{plan.interpretation.verificationStrategy}</span>
          </div>
        </div>

        {/* Interpreted Plan Details */}
        {showInterpretationDetails && (
          <div className="grid grid-cols-1 md:grid-cols-3 gap-3 pt-2 border-t border-slate-200 dark:border-slate-800 text-xs">
            <div className="p-3 rounded-lg bg-slate-50 dark:bg-slate-950/60 border border-slate-200 dark:border-slate-800 space-y-1">
              <div className="font-semibold text-slate-700 dark:text-slate-300">Expected Outcome</div>
              <p className="text-slate-600 dark:text-slate-400">{plan.interpretation.expectedOutcome}</p>
            </div>
            <div className="p-3 rounded-lg bg-slate-50 dark:bg-slate-950/60 border border-slate-200 dark:border-slate-800 space-y-1">
              <div className="font-semibold text-slate-700 dark:text-slate-300">
                Required Functions & Worksheets
              </div>
              <p className="font-mono text-emerald-700 dark:text-emerald-300">
                {plan.interpretation.requiredFunctions.join(', ') || 'Standard formulas'}
              </p>
              <p className="text-slate-500 dark:text-slate-400">
                Sheets: {plan.interpretation.requiredWorksheets.join(', ')}
              </p>
            </div>
            <div className="p-3 rounded-lg bg-slate-50 dark:bg-slate-950/60 border border-slate-200 dark:border-slate-800 space-y-1">
              <div className="font-semibold text-slate-700 dark:text-slate-300">
                Supplied Data & Assumptions
              </div>
              <p className="text-slate-600 dark:text-slate-400">{plan.interpretation.suppliedDataSummary}</p>
              {plan.interpretation.assumptions.length > 0 && (
                <p className="text-slate-500 dark:text-slate-400">
                  Assumptions: {plan.interpretation.assumptions.join('; ')}
                </p>
              )}
            </div>
          </div>
        )}
      </div>

      {/* Clickable Cell Operation Audit Trail */}
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl overflow-hidden">
        <div className="px-4 py-2.5 border-b border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950/60 flex flex-wrap items-center justify-between gap-2">
          <span className="text-xs font-semibold text-slate-800 dark:text-slate-200">
            Cell Operation Audit Trail (click any step to inspect & locate cell)
          </span>
          <div className="flex items-center gap-1 p-0.5 bg-slate-200/70 dark:bg-slate-800 rounded-md">
            {(['all', 'completed', 'pending', 'failed'] as const).map((f) => (
              <button
                key={f}
                type="button"
                onClick={() => setStatusFilter(f)}
                className={`px-2 py-0.5 text-[11px] font-medium rounded capitalize ${
                  statusFilter === f
                    ? 'bg-white dark:bg-slate-900 text-slate-900 dark:text-slate-100'
                    : 'text-slate-600 dark:text-slate-400'
                }`}
              >
                {f}
              </button>
            ))}
          </div>
        </div>

        <div className="max-h-72 overflow-y-auto overflow-x-auto">
          <table className="w-full text-left text-xs">
            <thead className="sticky top-0 bg-slate-50 dark:bg-slate-950 text-slate-500 border-b border-slate-200 dark:border-slate-800">
              <tr>
                <th className="py-2 px-3 w-12">#</th>
                <th className="py-2 px-3">Cell</th>
                <th className="py-2 px-3">Operation</th>
                <th className="py-2 px-3">Value / Formula</th>
                <th className="py-2 px-3 text-right">Output</th>
                <th className="py-2 px-3">Verification</th>
                <th className="py-2 px-3">Explanation</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 dark:divide-slate-800/80">
              {filteredRecords.map((rec) => {
                const isSelected = inspectedRecordId === rec.id;
                const isCurrent = records[activeIndex]?.id === rec.id;
                return (
                  <tr
                    key={rec.id}
                    onClick={() => onInspectRecord(rec)}
                    className={`cursor-pointer transition-colors ${
                      isSelected
                        ? 'bg-emerald-50/80 dark:bg-emerald-950/40'
                        : isCurrent
                          ? 'bg-amber-50/60 dark:bg-amber-950/25'
                          : 'hover:bg-slate-50 dark:hover:bg-slate-800/40'
                    }`}
                  >
                    <td className="py-2 px-3 font-mono tabular-nums text-slate-500">{rec.sequence}</td>
                    <td className="py-2 px-3 font-mono font-semibold text-slate-900 dark:text-slate-100 whitespace-nowrap">
                      {rec.sheetName}!{rec.cellRef}
                    </td>
                    <td className="py-2 px-3 capitalize text-slate-600 dark:text-slate-300 whitespace-nowrap">
                      {rec.operationType.replace('-', ' ')}
                    </td>
                    <td className="py-2 px-3 font-mono text-slate-800 dark:text-slate-200 max-w-[200px] truncate">
                      {rec.formula || String(rec.value ?? '')}
                    </td>
                    <td className="py-2 px-3 font-mono text-right tabular-nums text-emerald-700 dark:text-emerald-300 max-w-[140px] truncate">
                      {rec.status === 'pending'
                        ? '—'
                        : rec.actualOutput !== null && rec.actualOutput !== undefined
                          ? String(rec.actualOutput)
                          : ''}
                    </td>
                    <td className="py-2 px-3 whitespace-nowrap">
                      {rec.status === 'failed' ? (
                        <span className="inline-flex items-center gap-1 text-rose-600 dark:text-rose-400">
                          <AlertCircle className="w-3.5 h-3.5" />
                          Failed
                        </span>
                      ) : rec.status === 'completed' ? (
                        <span className="inline-flex items-center gap-1 text-emerald-600 dark:text-emerald-400">
                          <CheckCircle2 className="w-3.5 h-3.5" />
                          {rec.verificationStatus === 'verified-engine'
                            ? 'Verified'
                            : rec.verificationStatus === 'native-excel-required'
                              ? 'Excel 365'
                              : 'Done'}
                        </span>
                      ) : isCurrent ? (
                        <span className="inline-flex items-center gap-1 text-amber-600 dark:text-amber-400">
                          <CircleDot className="w-3.5 h-3.5" />
                          Next
                        </span>
                      ) : (
                        <span className="inline-flex items-center gap-1 text-slate-400">
                          <Clock className="w-3.5 h-3.5" />
                          Pending
                        </span>
                      )}
                    </td>
                    <td className="py-2 px-3 text-slate-600 dark:text-slate-400 max-w-xs truncate">
                      {rec.simpleExplanation}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
};
