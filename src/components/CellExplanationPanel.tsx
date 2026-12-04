import React, { useEffect, useState } from 'react';
import {
  AlertTriangle,
  BookOpen,
  CheckCircle2,
  Clock,
  Code2,
  Cpu,
  Lightbulb,
  Play,
  ShieldCheck,
} from 'lucide-react';
import type { ExecutedCellRecord, LearningMode, WorkbookModel } from '../types/excel';
import { evaluatePracticeAttempt } from '../services/StepExecutionEngine';

interface CellExplanationPanelProps {
  record: ExecutedCellRecord | null;
  totalSteps: number;
  explanationDepth: 'simple' | 'technical';
  onChangeExplanationDepth: (depth: 'simple' | 'technical') => void;
  learningMode: LearningMode;
  workbook: WorkbookModel;
  waitingForPracticeAttempt: boolean;
  onPracticePassedAndAdvance: () => void;
}

const VERIFICATION_META: Record<
  ExecutedCellRecord['verificationStatus'],
  { label: string; colorClass: string }
> = {
  'verified-engine': {
    label: 'Verified by HyperFormula Engine',
    colorClass: 'text-emerald-700 dark:text-emerald-300',
  },
  'syntax-checked': {
    label: 'Syntax Verified (Pending Run)',
    colorClass: 'text-sky-700 dark:text-sky-300',
  },
  'native-excel-required': {
    label: 'Syntax Checked · Requires Excel 365',
    colorClass: 'text-amber-700 dark:text-amber-300',
  },
  'data-entered': {
    label: 'Cell Populated',
    colorClass: 'text-slate-600 dark:text-slate-300',
  },
  failed: {
    label: 'Verification Failed',
    colorClass: 'text-rose-700 dark:text-rose-300',
  },
};

export const CellExplanationPanel: React.FC<CellExplanationPanelProps> = ({
  record,
  totalSteps,
  explanationDepth,
  onChangeExplanationDepth,
  learningMode,
  workbook,
  waitingForPracticeAttempt,
  onPracticePassedAndAdvance,
}) => {
  const [practiceInput, setPracticeInput] = useState('');
  const [practiceResult, setPracticeResult] = useState<{
    matched: boolean;
    feedback: string;
    userOutput?: string;
  } | null>(null);

  useEffect(() => {
    setPracticeInput('');
    setPracticeResult(null);
  }, [record?.id, waitingForPracticeAttempt]);

  if (!record) {
    return (
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-6 h-full flex flex-col items-center justify-center text-center space-y-2">
        <BookOpen className="w-7 h-7 text-slate-300 dark:text-slate-700" />
        <p className="text-sm font-medium text-slate-700 dark:text-slate-300">
          Step-by-Step Tutor Explanation Panel
        </p>
        <p className="text-xs text-slate-500 dark:text-slate-400 max-w-xs">
          Start execution or select any step in the timeline to inspect cell logic, formula breakdowns, and independent calculation verification.
        </p>
      </div>
    );
  }

  const verMeta = VERIFICATION_META[record.verificationStatus];
  const isFormula = Boolean(record.formula) || record.operationType === 'enter-formula';
  const showPracticeGate =
    waitingForPracticeAttempt &&
    (learningMode === 'guided-learning' || learningMode === 'independent-practice') &&
    isFormula &&
    record.status === 'pending';

  const handleCheckAttempt = (e: React.FormEvent) => {
    e.preventDefault();
    const res = evaluatePracticeAttempt(practiceInput, record, workbook);
    setPracticeResult(res);
  };

  return (
    <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl flex flex-col overflow-hidden h-full">
      {/* Header */}
      <div className="px-4 py-3 border-b border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950/60 flex items-center justify-between gap-2">
        <div className="min-w-0">
          <div className="flex items-center gap-2 text-xs font-mono text-slate-500 dark:text-slate-400 tabular-nums">
            <span className="font-semibold text-slate-900 dark:text-slate-100">
              Step {record.sequence} / {totalSteps}
            </span>
            <span aria-hidden="true">·</span>
            <span className="text-emerald-700 dark:text-emerald-300 font-semibold">
              {record.sheetName}!{record.cellRef}
            </span>
            <span aria-hidden="true">·</span>
            <span className="capitalize">{record.operationType.replace('-', ' ')}</span>
          </div>
          <div className={`mt-1 flex items-center gap-1.5 text-xs font-medium ${verMeta.colorClass}`}>
            {record.status === 'failed' ? (
              <AlertTriangle className="w-3.5 h-3.5 shrink-0" />
            ) : record.status === 'completed' ? (
              <ShieldCheck className="w-3.5 h-3.5 shrink-0" />
            ) : (
              <Clock className="w-3.5 h-3.5 shrink-0" />
            )}
            <span>{record.status === 'pending' ? 'Ready to Execute' : verMeta.label}</span>
          </div>
        </div>

        <div className="flex items-center gap-1 p-0.5 rounded-lg bg-slate-200/70 dark:bg-slate-800 shrink-0">
          <button
            type="button"
            onClick={() => onChangeExplanationDepth('simple')}
            className={`px-2 py-1 text-[11px] font-medium rounded-md transition-colors ${
              explanationDepth === 'simple'
                ? 'bg-white dark:bg-slate-900 text-slate-900 dark:text-slate-100'
                : 'text-slate-600 dark:text-slate-400'
            }`}
          >
            Simple
          </button>
          <button
            type="button"
            onClick={() => onChangeExplanationDepth('technical')}
            className={`px-2 py-1 text-[11px] font-medium rounded-md transition-colors ${
              explanationDepth === 'technical'
                ? 'bg-white dark:bg-slate-900 text-slate-900 dark:text-slate-100'
                : 'text-slate-600 dark:text-slate-400'
            }`}
          >
            Technical
          </button>
        </div>
      </div>

      {/* Body */}
      <div className="p-4 space-y-4 overflow-y-auto flex-1 text-xs">
        {/* Practice Mode Prompt */}
        {showPracticeGate && (
          <form
            onSubmit={handleCheckAttempt}
            className="p-3.5 rounded-lg border border-sky-200 dark:border-sky-900 bg-sky-50/70 dark:bg-sky-950/30 space-y-2.5"
          >
            <div className="flex items-center gap-1.5 font-semibold text-sky-900 dark:text-sky-200">
              <Lightbulb className="w-4 h-4 text-sky-600 dark:text-sky-400" />
              <span>
                {learningMode === 'guided-learning'
                  ? `Guided Practice: Enter formula for ${record.sheetName}!${record.cellRef}`
                  : `Practice Challenge: Write the formula for ${record.sheetName}!${record.cellRef}`}
              </span>
            </div>
            {learningMode === 'guided-learning' && record.formulaReason && (
              <p className="text-sky-800 dark:text-sky-300 leading-relaxed">
                Hint: {record.formulaReason}
              </p>
            )}
            <div className="flex flex-wrap items-center gap-2">
              <input
                type="text"
                value={practiceInput}
                onChange={(e) => setPracticeInput(e.target.value)}
                placeholder="Type formula starting with = (e.g., =B2*C2)"
                className="flex-1 min-w-[180px] px-2.5 py-1.5 rounded-lg border border-sky-200 dark:border-sky-800 bg-white dark:bg-slate-950 font-mono text-xs text-slate-900 dark:text-slate-100 focus:outline-none focus:ring-2 focus:ring-sky-500"
              />
              <button
                type="submit"
                className="px-3 py-1.5 rounded-lg bg-sky-600 text-white font-medium hover:bg-sky-700"
              >
                Check Formula
              </button>
              <button
                type="button"
                onClick={onPracticePassedAndAdvance}
                className="inline-flex items-center gap-1 px-3 py-1.5 rounded-lg bg-emerald-600 text-white font-medium hover:bg-emerald-700"
              >
                <Play className="w-3 h-3" />
                {learningMode === 'guided-learning' ? 'Show Solution Step' : 'Execute Step'}
              </button>
            </div>
            {practiceResult && (
              <div
                className={`p-2 rounded text-[11px] font-medium ${
                  practiceResult.matched
                    ? 'bg-emerald-100/80 dark:bg-emerald-950/60 text-emerald-800 dark:text-emerald-200'
                    : 'bg-amber-100/80 dark:bg-amber-950/60 text-amber-800 dark:text-amber-200'
                }`}
              >
                {practiceResult.feedback}
              </div>
            )}
          </form>
        )}

        {/* Active Explanation */}
        <div className="space-y-1.5">
          <div className="text-[11px] font-semibold uppercase tracking-wide text-slate-400">
            {explanationDepth === 'simple' ? 'Plain-Language Explanation' : 'Technical Specification'}
          </div>
          <p className="text-sm text-slate-800 dark:text-slate-100 leading-relaxed">
            {explanationDepth === 'simple' ? record.simpleExplanation : record.technicalExplanation}
          </p>
        </div>

        {/* Formula / Value + Result Comparison */}
        <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
          <div className="p-3 rounded-lg border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950/60 space-y-1">
            <div className="text-[11px] font-medium text-slate-500 dark:text-slate-400">
              {isFormula ? 'Formula Entered' : 'Value Written'}
            </div>
            <div className="font-mono font-semibold text-slate-900 dark:text-slate-100 break-all">
              {showPracticeGate && learningMode === 'independent-practice'
                ? '[Hidden until you attempt or reveal]'
                : record.formula || String(record.value ?? '')}
            </div>
          </div>

          <div className="p-3 rounded-lg border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950/60 space-y-1">
            <div className="text-[11px] font-medium text-slate-500 dark:text-slate-400">
              {record.status === 'pending' ? 'Expected Output' : 'Calculated & Verified Output'}
            </div>
            <div className="font-mono font-semibold text-emerald-700 dark:text-emerald-300 tabular-nums break-all">
              {record.status === 'pending'
                ? record.expectedOutput || 'Awaiting step execution'
                : record.actualOutput !== null && record.actualOutput !== undefined
                  ? String(record.actualOutput)
                  : 'Empty'}
            </div>
          </div>
        </div>

        {record.crossCheckNote && record.status !== 'pending' && (
          <div className="flex items-start gap-2 p-2.5 rounded-lg bg-emerald-50/60 dark:bg-emerald-950/20 border border-emerald-200/70 dark:border-emerald-900/60 text-emerald-800 dark:text-emerald-300">
            <CheckCircle2 className="w-4 h-4 shrink-0 mt-0.5" />
            <span>{record.crossCheckNote}</span>
          </div>
        )}

        {record.errorMessage && (
          <div className="flex items-start gap-2 p-2.5 rounded-lg bg-rose-50 dark:bg-rose-950/30 border border-rose-200 dark:border-rose-900 text-rose-700 dark:text-rose-300">
            <AlertTriangle className="w-4 h-4 shrink-0 mt-0.5" />
            <span>{record.errorMessage}</span>
          </div>
        )}

        {/* Why Formula Works */}
        {record.formulaReason && (
          <div className="space-y-1">
            <div className="flex items-center gap-1.5 text-[11px] font-semibold uppercase tracking-wide text-slate-400">
              <Cpu className="w-3.5 h-3.5" />
              <span>Why This Formula Is Used</span>
            </div>
            <p className="text-slate-700 dark:text-slate-300 leading-relaxed">{record.formulaReason}</p>
          </div>
        )}

        {/* Function-by-Function Breakdown */}
        {record.functionBreakdown && record.functionBreakdown.length > 0 && (
          <div className="space-y-1.5">
            <div className="flex items-center gap-1.5 text-[11px] font-semibold uppercase tracking-wide text-slate-400">
              <Code2 className="w-3.5 h-3.5" />
              <span>Function-by-Function Breakdown</span>
            </div>
            <div className="space-y-1.5">
              {record.functionBreakdown.map((item) => (
                <div
                  key={item.fn}
                  className="p-2 rounded-lg border border-slate-200 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-950/40"
                >
                  <span className="font-mono font-semibold text-emerald-700 dark:text-emerald-300">
                    {item.fn}()
                  </span>
                  <span className="text-slate-600 dark:text-slate-400"> — {item.role}</span>
                </div>
              ))}
            </div>
          </div>
        )}

        {/* Cell Dependencies & Calculation Order */}
        {(record.cellDependencies && record.cellDependencies.length > 0) || record.durationMs !== undefined ? (
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 pt-1">
            {record.cellDependencies && record.cellDependencies.length > 0 && (
              <div className="space-y-1">
                <div className="text-[11px] font-semibold uppercase tracking-wide text-slate-400">
                  Cell Dependencies
                </div>
                <div className="font-mono text-slate-800 dark:text-slate-200">
                  {record.cellDependencies.join(', ')}
                </div>
              </div>
            )}
            <div className="space-y-1">
              <div className="text-[11px] font-semibold uppercase tracking-wide text-slate-400">
                Calculation Order
              </div>
              <div className="text-slate-700 dark:text-slate-300 tabular-nums">
                Step #{record.sequence} (after referenced inputs are populated)
              </div>
            </div>
          </div>
        ) : null}

        {/* Common Errors & How to Avoid Them */}
        {record.commonErrors && (
          <div className="p-3 rounded-lg border border-amber-200/80 dark:border-amber-900/50 bg-amber-50/50 dark:bg-amber-950/20 space-y-1">
            <div className="text-[11px] font-semibold uppercase tracking-wide text-amber-800 dark:text-amber-300">
              Common Errors & Avoidance Tip
            </div>
            <p className="text-amber-900/90 dark:text-amber-200 leading-relaxed">{record.commonErrors}</p>
          </div>
        )}
      </div>
    </div>
  );
};
