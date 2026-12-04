import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  Download,
  Pause,
  Play,
  RotateCcw,
  SkipForward,
  Square,
  RefreshCw,
} from 'lucide-react';
import { useApp } from '../contexts/AppContext';
import { ExecutionConsole } from '../components/ExecutionConsole';
import {
  getQuestionByIndex,
  queryQuestions,
  QUESTION_CATEGORIES,
  TOTAL_10K_QUESTIONS,
} from '../data/questionBank10k';
import type { ExecutionLogEntry, ExecutionQuestionResult } from '../types/excel';
import {
  clearEngineCheckpoint,
  evaluateQuestionLocally,
  export10kResultsToSafeCsv,
  export10kResultsToXlsx,
  getEstimatedRemainingSeconds,
  getSpeedDelayMs,
  loadEngineCheckpoint,
  saveEngineCheckpoint,
  type EngineSpeedMode,
} from '../utils/sequential10kEngine';

export const Engine10kPage: React.FC = () => {
  const { recordExecutionRun, user, activeWorkspace, addNotification } = useApp();

  const savedCheckpoint = useMemo(() => loadEngineCheckpoint(), []);

  const [runId, setRunId] = useState(() => savedCheckpoint?.runId || `run10k_${Date.now()}`);
  const [targetQuestions, setTargetQuestions] = useState<number>(
    savedCheckpoint?.totalQuestions || TOTAL_10K_QUESTIONS,
  );
  const [batchSize, setBatchSize] = useState<number>(savedCheckpoint?.batchSize || 50);
  const [speedMode, setSpeedMode] = useState<EngineSpeedMode>(savedCheckpoint?.speedMode || 'fast');

  const [status, setStatus] = useState<'idle' | 'running' | 'paused' | 'completed' | 'stopped'>(
    savedCheckpoint?.status === 'running' ? 'paused' : savedCheckpoint?.status || 'idle',
  );
  const [currentIndex, setCurrentIndex] = useState<number>(savedCheckpoint?.currentIndex || 0);
  const [completedCount, setCompletedCount] = useState<number>(savedCheckpoint?.completedCount || 0);
  const [failedCount, setFailedCount] = useState<number>(savedCheckpoint?.failedCount || 0);
  const [skippedCount, setSkippedCount] = useState<number>(savedCheckpoint?.skippedCount || 0);
  const [elapsedMs, setElapsedMs] = useState<number>(savedCheckpoint?.elapsedMs || 0);
  const [results, setResults] = useState<ExecutionQuestionResult[]>(savedCheckpoint?.results || []);
  const [logs, setLogs] = useState<ExecutionLogEntry[]>([]);

  // Question Bank Explorer state
  const [bankSearch, setBankSearch] = useState('');
  const [bankCategory, setBankCategory] = useState('All');
  const [bankPage, setBankPage] = useState(0);

  const runIdRef = useRef(runId);
  runIdRef.current = runId;
  const runCreatedAtRef = useRef<string>(savedCheckpoint?.updatedAt || new Date().toISOString());
  const targetQuestionsRef = useRef(targetQuestions);
  targetQuestionsRef.current = targetQuestions;
  const batchSizeRef = useRef(batchSize);
  batchSizeRef.current = batchSize;
  const speedModeRef = useRef(speedMode);
  speedModeRef.current = speedMode;

  const statusRef = useRef(status);
  statusRef.current = status;
  const indexRef = useRef(currentIndex);
  indexRef.current = currentIndex;
  const completedRef = useRef(completedCount);
  completedRef.current = completedCount;
  const failedRef = useRef(failedCount);
  failedRef.current = failedCount;
  const skippedRef = useRef(skippedCount);
  skippedRef.current = skippedCount;
  const elapsedRef = useRef(elapsedMs);
  elapsedRef.current = elapsedMs;
  const resultsRef = useRef(results);
  resultsRef.current = results;

  const timerRef = useRef<number | null>(null);

  const stopTimer = () => {
    if (timerRef.current !== null) {
      window.clearTimeout(timerRef.current);
      timerRef.current = null;
    }
  };

  useEffect(() => {
    return () => {
      statusRef.current = 'paused';
      stopTimer();
    };
  }, []);

  const persistCheckpointAndRun = (nextStatus: 'idle' | 'running' | 'paused' | 'completed' | 'stopped') => {
    const nowIso = new Date().toISOString();
    saveEngineCheckpoint({
      runId: runIdRef.current,
      totalQuestions: targetQuestionsRef.current,
      currentIndex: indexRef.current,
      completedCount: completedRef.current,
      failedCount: failedRef.current,
      skippedCount: skippedRef.current,
      batchSize: batchSizeRef.current,
      speedMode: speedModeRef.current,
      status: nextStatus,
      elapsedMs: elapsedRef.current,
      results: resultsRef.current,
      updatedAt: nowIso,
    });

    if (nextStatus !== 'idle') {
      void recordExecutionRun({
        id: runIdRef.current,
        ownerId: user?.uid || 'local_user',
        workspaceId: activeWorkspace.id,
        mode: 'sequential-10k',
        status: nextStatus,
        totalQuestions: targetQuestionsRef.current,
        completedQuestions: completedRef.current,
        failedQuestions: failedRef.current,
        currentIndex: indexRef.current,
        batchSize: batchSizeRef.current,
        durationMs: Math.round(elapsedRef.current),
        createdAt: runCreatedAtRef.current,
        updatedAt: nowIso,
      });
    }
  };

  const processNextBatch = () => {
    if (statusRef.current !== 'running') return;

    const target = targetQuestionsRef.current;
    const currentBatchSize = batchSizeRef.current;
    const idx = indexRef.current;
    if (idx >= target) {
      setStatus('completed');
      statusRef.current = 'completed';
      persistCheckpointAndRun('completed');
      addNotification({
        title: '10K Engine Completed',
        message: `Processed ${completedRef.current.toLocaleString()} questions (${failedRef.current} failed).`,
        type: 'success',
      });
      return;
    }

    const batchStart = performance.now();
    const endIdx = Math.min(idx + currentBatchSize, target);
    const batchResults: ExecutionQuestionResult[] = [];
    const batchLogs: ExecutionLogEntry[] = [];
    let okDelta = 0;
    let errDelta = 0;

    for (let i = idx; i < endIdx; i++) {
      const q = getQuestionByIndex(i);
      const { result, log } = evaluateQuestionLocally(q);
      batchResults.push(result);
      if (i === idx || i === endIdx - 1 || result.status === 'failed') {
        batchLogs.push(log);
      }
      if (result.status === 'failed') errDelta += 1;
      else okDelta += 1;
    }

    const batchElapsed = Math.max(1, performance.now() - batchStart);
    indexRef.current = endIdx;
    completedRef.current += okDelta;
    failedRef.current += errDelta;
    elapsedRef.current += batchElapsed;
    resultsRef.current.push(...batchResults);

    setCurrentIndex(endIdx);
    setCompletedCount(completedRef.current);
    setFailedCount(failedRef.current);
    setElapsedMs(elapsedRef.current);
    setResults([...resultsRef.current]);
    setLogs((prev) => [...batchLogs.reverse(), ...prev].slice(0, 120));

    if (endIdx % (currentBatchSize * 4) === 0 || endIdx >= target) {
      persistCheckpointAndRun(endIdx >= target ? 'completed' : 'running');
    }

    if (endIdx >= target) {
      setStatus('completed');
      statusRef.current = 'completed';
      addNotification({
        title: 'Sequential Run Complete',
        message: `Verified ${completedRef.current.toLocaleString()} of ${target.toLocaleString()} questions.`,
        type: 'success',
      });
      return;
    }

    timerRef.current = window.setTimeout(processNextBatch, getSpeedDelayMs(speedModeRef.current));
  };

  const handleStartOrResume = () => {
    if (statusRef.current === 'running' || statusRef.current === 'completed') return;
    stopTimer();
    setStatus('running');
    statusRef.current = 'running';
    timerRef.current = window.setTimeout(processNextBatch, 20);
  };

  const handlePause = () => {
    stopTimer();
    setStatus('paused');
    statusRef.current = 'paused';
    persistCheckpointAndRun('paused');
  };

  const handleStop = () => {
    stopTimer();
    setStatus('stopped');
    statusRef.current = 'stopped';
    persistCheckpointAndRun('stopped');
  };

  const handleRestart = () => {
    stopTimer();
    clearEngineCheckpoint();
    const newId = `run10k_${Date.now()}`;
    const nowIso = new Date().toISOString();
    setRunId(newId);
    runIdRef.current = newId;
    runCreatedAtRef.current = nowIso;
    setStatus('idle');
    statusRef.current = 'idle';
    setCurrentIndex(0);
    indexRef.current = 0;
    setCompletedCount(0);
    completedRef.current = 0;
    setFailedCount(0);
    failedRef.current = 0;
    setSkippedCount(0);
    skippedRef.current = 0;
    setElapsedMs(0);
    elapsedRef.current = 0;
    setResults([]);
    resultsRef.current = [];
    setLogs([]);
  };

  const handleSkipCurrent = () => {
    if (currentIndex >= targetQuestions) return;
    const skippedQ = getQuestionByIndex(currentIndex);
    const skipRes: ExecutionQuestionResult = {
      questionId: skippedQ.id,
      category: skippedQ.category,
      topic: skippedQ.topic,
      status: 'skipped',
      modernFormula: skippedQ.modernFormula,
      legacyFormula: skippedQ.legacyFormula,
      computedValue: 'Skipped by operator',
      validationStatus: 'syntax-checked',
      durationMs: 0,
    };
    indexRef.current += 1;
    skippedRef.current += 1;
    resultsRef.current = [...resultsRef.current, skipRes];
    setCurrentIndex(indexRef.current);
    setSkippedCount(skippedRef.current);
    setResults(resultsRef.current);
    setLogs((prev) => [
      {
        id: `skip_${skippedQ.id}_${Date.now()}`,
        timestamp: new Date().toLocaleTimeString(),
        level: 'warn',
        questionId: skippedQ.id,
        message: `Skipped Q#${skippedQ.id}: ${skippedQ.topic}`,
      },
      ...prev.slice(0, 119),
    ]);
  };

  const handleRetryFailed = () => {
    const failedItems = results.filter((r) => r.status === 'failed');
    if (failedItems.length === 0) return;
    let recovered = 0;
    const updated = results.map((r) => {
      if (r.status !== 'failed') return r;
      const q = getQuestionByIndex(r.questionId - 1);
      const { result } = evaluateQuestionLocally(q);
      if (result.status === 'completed') recovered += 1;
      return result;
    });
    setResults(updated);
    resultsRef.current = updated;
    setCompletedCount((c) => c + recovered);
    setFailedCount((f) => Math.max(0, f - recovered));
    addNotification({
      title: 'Retry Complete',
      message: `Re-evaluated ${failedItems.length} failed item(s); ${recovered} recovered.`,
      type: 'info',
    });
  };

  const processedTotal = completedCount + failedCount + skippedCount;
  const remainingCount = Math.max(0, targetQuestions - processedTotal);
  const progressPct = Math.min(100, Math.round((processedTotal / Math.max(targetQuestions, 1)) * 1000) / 10);
  const currentBatchNum = Math.floor(currentIndex / batchSize) + (currentIndex < targetQuestions ? 1 : 0);
  const avgMs = completedCount > 0 ? Math.round((elapsedMs / completedCount) * 100) / 100 : 0;
  const etaSeconds = getEstimatedRemainingSeconds(completedCount, remainingCount, elapsedMs);

  const bankQuery = useMemo(
    () => queryQuestions({ search: bankSearch, category: bankCategory, offset: bankPage * 15, limit: 15 }),
    [bankSearch, bankCategory, bankPage],
  );

  return (
    <div className="space-y-6">
      {/* Control Header */}
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-6 space-y-5">
        <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
          <div>
            <h2 className="font-display text-lg font-semibold text-slate-900 dark:text-slate-100">
              Sequential 10,000-Question Execution Engine
            </h2>
            <p className="text-xs text-slate-500 dark:text-slate-400">
              Chunked batch verification against HyperFormula with checkpoint recovery, pause/resume, skip, retry, and full workbook export.
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {status !== 'running' ? (
              <button
                type="button"
                onClick={handleStartOrResume}
                disabled={status === 'completed'}
                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-lg bg-emerald-600 text-white text-xs font-medium hover:bg-emerald-700 disabled:opacity-45"
              >
                <Play className="w-3.5 h-3.5" />
                {status === 'paused' || status === 'stopped' ? 'Resume Run' : 'Start Sequential Run'}
              </button>
            ) : (
              <button
                type="button"
                onClick={handlePause}
                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-lg bg-amber-600 text-white text-xs font-medium hover:bg-amber-700"
              >
                <Pause className="w-3.5 h-3.5" />
                Pause
              </button>
            )}

            <button
              type="button"
              onClick={handleSkipCurrent}
              disabled={currentIndex >= targetQuestions}
              className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 disabled:opacity-45"
            >
              <SkipForward className="w-3.5 h-3.5" />
              Skip
            </button>

            <button
              type="button"
              onClick={handleStop}
              disabled={status !== 'running' && status !== 'paused'}
              className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 disabled:opacity-45"
            >
              <Square className="w-3.5 h-3.5" />
              Stop
            </button>

            <button
              type="button"
              onClick={handleRestart}
              className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              Reset
            </button>

            {failedCount > 0 && (
              <button
                type="button"
                onClick={handleRetryFailed}
                className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg border border-rose-300 text-xs font-medium text-rose-700 dark:text-rose-300"
              >
                <RefreshCw className="w-3.5 h-3.5" />
                Retry Failed ({failedCount})
              </button>
            )}
          </div>
        </div>

        {/* Configuration Controls */}
        <div className="grid grid-cols-1 sm:grid-cols-3 gap-4 pt-2 border-t border-slate-200 dark:border-slate-800 text-xs">
          <div>
            <label className="block text-slate-500 mb-1">Workload Size</label>
            <select
              value={targetQuestions}
              disabled={status === 'running'}
              onChange={(e) => setTargetQuestions(Number(e.target.value))}
              className="w-full px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-800 dark:text-slate-200"
            >
              <option value={10000}>10,000 Questions (Full Bank)</option>
              <option value={2500}>2,500 Questions</option>
              <option value={1000}>1,000 Questions</option>
              <option value={250}>250 Questions</option>
            </select>
          </div>
          <div>
            <label className="block text-slate-500 mb-1">Batch Size</label>
            <select
              value={batchSize}
              onChange={(e) => setBatchSize(Number(e.target.value))}
              className="w-full px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-800 dark:text-slate-200"
            >
              <option value={10}>10 / batch</option>
              <option value={25}>25 / batch</option>
              <option value={50}>50 / batch</option>
              <option value={100}>100 / batch</option>
              <option value={250}>250 / batch</option>
            </select>
          </div>
          <div>
            <label className="block text-slate-500 mb-1">Execution Speed</label>
            <select
              value={speedMode}
              onChange={(e) => setSpeedMode(e.target.value as EngineSpeedMode)}
              className="w-full px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-800 dark:text-slate-200"
            >
              <option value="turbo">Turbo (12ms delay)</option>
              <option value="fast">Fast (45ms delay)</option>
              <option value="standard">Standard (160ms delay)</option>
            </select>
          </div>
        </div>

        {/* Progress Bar */}
        <div className="space-y-2">
          <div className="flex items-center justify-between text-xs font-mono tabular-nums">
            <span className="text-slate-700 dark:text-slate-300 font-medium capitalize">
              Status: {status} · Batch #{currentBatchNum}
            </span>
            <span className="text-emerald-700 dark:text-emerald-300 font-semibold">
              {progressPct}% ({processedTotal.toLocaleString()} / {targetQuestions.toLocaleString()})
            </span>
          </div>
          <div className="w-full h-2.5 bg-slate-100 dark:bg-slate-800 rounded-full overflow-hidden">
            <div
              className="h-full bg-emerald-600 transition-all duration-150"
              style={{ width: `${progressPct}%` }}
            />
          </div>
        </div>

        {/* Telemetry Strip */}
        <div className="grid grid-cols-2 sm:grid-cols-4 lg:grid-cols-7 gap-3 text-xs font-mono tabular-nums">
          <div className="p-2.5 rounded-lg bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
            <div className="font-sans text-slate-500">Total</div>
            <div className="font-semibold text-slate-900 dark:text-slate-100 mt-0.5">{targetQuestions.toLocaleString()}</div>
          </div>
          <div className="p-2.5 rounded-lg bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
            <div className="font-sans text-slate-500">Completed</div>
            <div className="font-semibold text-emerald-600 mt-0.5">{completedCount.toLocaleString()}</div>
          </div>
          <div className="p-2.5 rounded-lg bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
            <div className="font-sans text-slate-500">Failed</div>
            <div className="font-semibold text-rose-600 mt-0.5">{failedCount.toLocaleString()}</div>
          </div>
          <div className="p-2.5 rounded-lg bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
            <div className="font-sans text-slate-500">Remaining</div>
            <div className="font-semibold text-slate-900 dark:text-slate-100 mt-0.5">{remainingCount.toLocaleString()}</div>
          </div>
          <div className="p-2.5 rounded-lg bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
            <div className="font-sans text-slate-500">Duration</div>
            <div className="font-semibold text-slate-900 dark:text-slate-100 mt-0.5">{(elapsedMs / 1000).toFixed(1)}s</div>
          </div>
          <div className="p-2.5 rounded-lg bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
            <div className="font-sans text-slate-500">Avg / Question</div>
            <div className="font-semibold text-slate-900 dark:text-slate-100 mt-0.5">{avgMs}ms</div>
          </div>
          <div className="p-2.5 rounded-lg bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
            <div className="font-sans text-slate-500">Est. Remaining</div>
            <div className="font-semibold text-slate-900 dark:text-slate-100 mt-0.5">
              {etaSeconds !== null ? `${etaSeconds}s` : '—'}
            </div>
          </div>
        </div>

        {results.length > 0 && (
          <div className="flex flex-wrap items-center gap-2 pt-2">
            <button
              type="button"
              onClick={() =>
                export10kResultsToXlsx(results, {
                  totalQuestions: targetQuestions,
                  completedCount,
                  failedCount,
                  skippedCount,
                  elapsedMs,
                  status,
                })
              }
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-slate-900 dark:bg-slate-100 text-white dark:text-slate-900 text-xs font-medium"
            >
              <Download className="w-3.5 h-3.5" />
              Export Results (.xlsx)
            </button>
            <button
              type="button"
              onClick={() => export10kResultsToSafeCsv(results)}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200"
            >
              Export Safe CSV
            </button>
          </div>
        )}
      </div>

      {/* Live Execution Console */}
      <ExecutionConsole logs={logs} onClear={() => setLogs([])} />

      {/* 10,000-Question Bank Explorer */}
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl overflow-hidden">
        <div className="px-5 py-4 border-b border-slate-200 dark:border-slate-800 flex flex-wrap items-center justify-between gap-3">
          <div>
            <h3 className="font-display font-semibold text-base text-slate-900 dark:text-slate-100">
              Question Bank Explorer ({bankQuery.totalMatched.toLocaleString()} matching)
            </h3>
          </div>
          <div className="flex flex-wrap items-center gap-2 text-xs">
            <input
              type="text"
              value={bankSearch}
              onChange={(e) => {
                setBankSearch(e.target.value);
                setBankPage(0);
              }}
              placeholder="Search topic, formula, or ID..."
              className="px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-800 dark:text-slate-200"
            />
            <select
              value={bankCategory}
              onChange={(e) => {
                setBankCategory(e.target.value);
                setBankPage(0);
              }}
              className="px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-800 dark:text-slate-200"
            >
              <option value="All">All Categories</option>
              {QUESTION_CATEGORIES.map((c) => (
                <option key={c} value={c}>
                  {c}
                </option>
              ))}
            </select>
          </div>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full text-left text-xs">
            <thead className="bg-slate-50 dark:bg-slate-950/60 text-slate-500 border-b border-slate-200 dark:border-slate-800">
              <tr>
                <th className="py-2.5 px-4">ID</th>
                <th className="py-2.5 px-3">Category</th>
                <th className="py-2.5 px-3">Topic</th>
                <th className="py-2.5 px-3">Modern Formula</th>
                <th className="py-2.5 px-4">Legacy Alternative</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
              {bankQuery.items.map((item) => (
                <tr key={item.id} className="hover:bg-slate-50 dark:hover:bg-slate-800/40">
                  <td className="py-2.5 px-4 font-mono tabular-nums text-slate-500">#{item.id}</td>
                  <td className="py-2.5 px-3 text-slate-600 dark:text-slate-400 whitespace-nowrap">{item.category}</td>
                  <td className="py-2.5 px-3 font-medium text-slate-900 dark:text-slate-100">{item.topic}</td>
                  <td className="py-2.5 px-3 font-mono text-emerald-700 dark:text-emerald-300 max-w-xs truncate">
                    {item.modernFormula}
                  </td>
                  <td className="py-2.5 px-4 font-mono text-sky-700 dark:text-sky-300 max-w-xs truncate">
                    {item.legacyFormula}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>

        <div className="px-5 py-3 border-t border-slate-200 dark:border-slate-800 flex items-center justify-between text-xs text-slate-500">
          <span>
            Showing {bankPage * 15 + 1}–{Math.min((bankPage + 1) * 15, bankQuery.totalMatched)} of {bankQuery.totalMatched.toLocaleString()}
          </span>
          <div className="flex items-center gap-2">
            <button
              type="button"
              disabled={bankPage === 0}
              onClick={() => setBankPage((p) => Math.max(0, p - 1))}
              className="px-2.5 py-1 rounded border border-slate-200 dark:border-slate-700 disabled:opacity-40"
            >
              Previous
            </button>
            <button
              type="button"
              disabled={(bankPage + 1) * 15 >= bankQuery.totalMatched}
              onClick={() => setBankPage((p) => p + 1)}
              className="px-2.5 py-1 rounded border border-slate-200 dark:border-slate-700 disabled:opacity-40"
            >
              Next
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
