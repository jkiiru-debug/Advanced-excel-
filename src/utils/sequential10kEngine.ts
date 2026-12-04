import * as XLSX from 'xlsx';
import type {
  ExecutionLogEntry,
  ExecutionQuestionResult,
  QuestionItem,
} from '../types/excel';
import { getQuestionByIndex, TOTAL_10K_QUESTIONS } from '../data/questionBank10k';
import { evaluateSingleFormulaWithContext } from './formulaEngine';
import { sanitizeCsvCell } from './workbook';

export type EngineSpeedMode = 'turbo' | 'fast' | 'standard';

export interface EngineCheckpointState {
  runId: string;
  totalQuestions: number;
  currentIndex: number;
  completedCount: number;
  failedCount: number;
  skippedCount: number;
  batchSize: number;
  speedMode: EngineSpeedMode;
  status: 'idle' | 'running' | 'paused' | 'completed' | 'stopped';
  elapsedMs: number;
  results: ExecutionQuestionResult[];
  updatedAt: string;
}

const CHECKPOINT_STORAGE_KEY = 'sheetcraft_10k_checkpoint_v2';

export function saveEngineCheckpoint(state: EngineCheckpointState): void {
  try {
    // Store latest 1000 detailed results + aggregate counters to fit browser localStorage quota safely
    const compact: EngineCheckpointState = {
      ...state,
      results: state.results.slice(-1000),
    };
    localStorage.setItem(CHECKPOINT_STORAGE_KEY, JSON.stringify(compact));
  } catch {
    // Ignore storage quota errors cleanly
  }
}

export function loadEngineCheckpoint(): EngineCheckpointState | null {
  try {
    const raw = localStorage.getItem(CHECKPOINT_STORAGE_KEY);
    if (!raw) return null;
    return JSON.parse(raw) as EngineCheckpointState;
  } catch {
    return null;
  }
}

export function clearEngineCheckpoint(): void {
  try {
    localStorage.removeItem(CHECKPOINT_STORAGE_KEY);
  } catch {
    // ignore
  }
}

export function evaluateQuestionLocally(question: QuestionItem): {
  result: ExecutionQuestionResult;
  log: ExecutionLogEntry;
} {
  const start = performance.now();

  // Evaluate legacy formula first for actual numeric calculation via HyperFormula, then fallback to modern formula check
  const legacyEval = evaluateSingleFormulaWithContext(
    question.legacyFormula,
    question.sampleHeaders,
    question.sampleRows,
  );
  const modernEval = evaluateSingleFormulaWithContext(
    question.modernFormula,
    question.sampleHeaders,
    question.sampleRows,
  );

  const durationMs = Math.max(0.1, Math.round((performance.now() - start) * 100) / 100);

  let computedValue = '';
  let validationStatus: ExecutionQuestionResult['validationStatus'] = 'syntax-checked';
  let status: ExecutionQuestionResult['status'] = 'completed';
  let errorMessage: string | undefined;

  if (modernEval.status === 'verified-engine') {
    computedValue = String(modernEval.computedValue ?? '');
    validationStatus = 'verified-engine';
  } else if (legacyEval.status === 'verified-engine') {
    computedValue = String(legacyEval.computedValue ?? '');
    validationStatus = 'verified-engine';
  } else if (modernEval.status === 'syntax-checked') {
    computedValue = 'Excel 365 Syntax Verified';
    validationStatus = 'syntax-checked';
  } else {
    status = 'failed';
    validationStatus = 'error';
    errorMessage = modernEval.error || legacyEval.error || 'Formula verification failed';
    computedValue = String(modernEval.computedValue ?? '#ERROR!');
  }

  const result: ExecutionQuestionResult = {
    questionId: question.id,
    category: question.category,
    topic: question.topic,
    status,
    modernFormula: question.modernFormula,
    legacyFormula: question.legacyFormula,
    computedValue,
    validationStatus,
    durationMs,
    errorMessage,
  };

  const log: ExecutionLogEntry = {
    id: `log_${question.id}_${Date.now()}`,
    timestamp: new Date().toLocaleTimeString(),
    level: status === 'failed' ? 'error' : validationStatus === 'verified-engine' ? 'success' : 'info',
    questionId: question.id,
    message:
      status === 'failed'
        ? `Q#${question.id} failed verification: ${errorMessage}`
        : `Q#${question.id} [${question.category}] -> ${computedValue}`,
    formula: question.modernFormula,
    computedValue,
    durationMs,
  };

  return { result, log };
}

export function getSpeedDelayMs(mode: EngineSpeedMode): number {
  if (mode === 'turbo') return 12;
  if (mode === 'fast') return 45;
  return 160;
}

export function getEstimatedRemainingSeconds(
  completedCount: number,
  remainingCount: number,
  elapsedMs: number,
): number | null {
  if (completedCount < 5 || elapsedMs <= 0 || remainingCount <= 0) return null;
  const avgMsPerItem = elapsedMs / completedCount;
  return Math.round((avgMsPerItem * remainingCount) / 1000);
}

export function export10kResultsToXlsx(
  results: ExecutionQuestionResult[],
  summary: {
    totalQuestions: number;
    completedCount: number;
    failedCount: number;
    skippedCount: number;
    elapsedMs: number;
    status: string;
  },
): void {
  const wb = XLSX.utils.book_new();

  const summaryRows = [
    ['SheetCraft Studio — Sequential 10,000-Question Execution Report'],
    ['Generated At', new Date().toISOString()],
    ['Run Status', summary.status],
    ['Target Question Count', summary.totalQuestions],
    ['Completed Questions', summary.completedCount],
    ['Failed Questions', summary.failedCount],
    ['Skipped Questions', summary.skippedCount],
    ['Remaining Questions', Math.max(0, summary.totalQuestions - summary.completedCount - summary.failedCount - summary.skippedCount)],
    ['Processing Duration (sec)', Math.round(summary.elapsedMs / 100) / 10],
  ];
  const summaryWs = XLSX.utils.aoa_to_sheet(summaryRows);
  summaryWs['!cols'] = [{ wch: 30 }, { wch: 32 }];
  XLSX.utils.book_append_sheet(wb, summaryWs, 'Execution_Summary');

  const detailHeaders = [
    'Question ID',
    'Category',
    'Topic',
    'Status',
    'Modern Formula',
    'Legacy Formula',
    'Computed Value',
    'Verification Status',
    'Duration (ms)',
    'Error',
  ];
  const detailRows = results.map((r) => [
    r.questionId,
    r.category,
    r.topic,
    r.status,
    r.modernFormula,
    r.legacyFormula,
    r.computedValue,
    r.validationStatus,
    r.durationMs,
    r.errorMessage || '',
  ]);
  const detailWs = XLSX.utils.aoa_to_sheet([detailHeaders, ...detailRows]);
  detailWs['!cols'] = [
    { wch: 12 },
    { wch: 26 },
    { wch: 34 },
    { wch: 12 },
    { wch: 36 },
    { wch: 36 },
    { wch: 20 },
    { wch: 18 },
    { wch: 12 },
    { wch: 30 },
  ];
  XLSX.utils.book_append_sheet(wb, detailWs, 'Processed_Questions');

  XLSX.writeFile(wb, `SheetCraft_10k_Execution_${new Date().toISOString().slice(0, 10)}.xlsx`);
}

export function export10kResultsToSafeCsv(results: ExecutionQuestionResult[]): void {
  const headers = ['Question ID', 'Category', 'Topic', 'Status', 'Modern Formula', 'Legacy Formula', 'Computed Value', 'Verification'];
  const lines = [
    headers.map(sanitizeCsvCell).join(','),
    ...results.map((r) =>
      [
        r.questionId,
        r.category,
        r.topic,
        r.status,
        r.modernFormula,
        r.legacyFormula,
        r.computedValue,
        r.validationStatus,
      ]
        .map(sanitizeCsvCell)
        .join(','),
    ),
  ];

  const blob = new Blob([lines.join('\n')], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `SheetCraft_10k_Results_${new Date().toISOString().slice(0, 10)}.csv`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

export { getQuestionByIndex, TOTAL_10K_QUESTIONS };
