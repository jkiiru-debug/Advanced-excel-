import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  Loader2,
  Play,
  RotateCcw,
  Sparkles,
  Terminal,
} from 'lucide-react';
import type {
  ExecutedCellRecord,
  ExecutionPlan,
  LiveSolverSpeed,
  WorkbookModel,
} from '../types/excel';
import { useApp } from '../contexts/AppContext';
import { generateLiveExecutionPlan } from '../services/QuestionInterpreter';
import {
  createLiveSandboxWorkbook,
  livePlanToStepExecutionPlan,
} from '../services/ExecutionPlanner';
import {
  HumanPacedStepRunner,
  type LiveRunnerSnapshot,
} from '../services/StepExecutionEngine';
import { exportStepAuditToXlsx } from '../services/ExecutionAuditService';
import { evaluateWorkbook, refToCellCoords } from '../utils/formulaEngine';
import { formatCellDisplay } from '../utils/workbook';
import { StepByStepController } from '../components/StepByStepController';
import { SpreadsheetGrid, type GridExecutionHighlights } from '../components/SpreadsheetGrid';
import { CellExplanationPanel } from '../components/CellExplanationPanel';
import { ExecutionTimeline } from '../components/ExecutionTimeline';
import { ExecutionConsole } from '../components/ExecutionConsole';

interface ExampleQuestionPreset {
  id: string;
  label: string;
  question: string;
}

const EXAMPLE_PRESETS: ExampleQuestionPreset[] = [
  {
    id: 'loan-amortization',
    label: 'Loan Amortization',
    question:
      'Calculate the monthly payment and total loan summary for a $250,000 mortgage at 6.0% annual interest over 30 years. Include Principal, Annual Rate, Years, Monthly Rate (=Annual Rate/12), Total Months (=Years*12), Monthly Payment using PMT, Total Paid over 30 years, and Total Interest Paid.',
  },
  {
    id: 'break-even',
    label: 'Break-Even Analysis',
    question:
      'A hardware startup has Fixed Costs of $45,000, Selling Price per Unit of $150, and Variable Cost per Unit of $60. Build a clean break-even model computing Contribution Margin per Unit, Contribution Margin Ratio, Break-Even Units, and Break-Even Revenue.',
  },
  {
    id: 'weighted-gpa',
    label: 'Weighted GPA',
    question:
      'Calculate a student weighted GPA across 4 courses: Calculus (4 credits, grade points 3.7), Algorithms (3 credits, grade points 4.0), Physics (4 credits, grade points 3.3), and Economics (3 credits, grade points 3.7). Compute Quality Points per course, Total Credits, Total Quality Points, and Final Weighted GPA.',
  },
  {
    id: 'sales-variance',
    label: 'Sales Variance',
    question:
      'Analyze Q1 Regional Sales vs Target: North (Target 120000, Actual 135000), South (Target 95000, Actual 88000), East (Target 110000, Actual 118500), West (Target 80000, Actual 76000). Compute Dollar Variance, % Variance, Performance Status ("Above" or "Below"), and Total Net Variance.',
  },
];

const DEFAULT_SHEET_NAME = 'LiveSolver';

function createIdleSnapshot(
  plan: ExecutionPlan | null,
  ownerId: string,
  workspaceId: string,
): LiveRunnerSnapshot {
  return {
    status: 'idle',
    subPhase: 'idle',
    currentStepIndex: 0,
    activeStep: null,
    aiActiveCell: null,
    aiPrecedentCells: [],
    aiAnswerCell: null,
    aiTypingText: null,
    workbook: createLiveSandboxWorkbook(plan, ownerId, workspaceId, DEFAULT_SHEET_NAME),
    records: [],
    logs: [],
    elapsedMs: 0,
  };
}

export const LiveSolverPage: React.FC = () => {
  const {
    user,
    activeWorkspace,
    aiProvider,
    setAiProvider,
    aiModel,
    setAiModel,
    serverHealth,
    incrementAiUsage,
    duplicateWorkbook,
    setActivePage,
    addNotification,
  } = useApp();

  const ownerId = user?.uid || 'local_user';
  const workspaceId = activeWorkspace.id;

  const [question, setQuestion] = useState('');
  const [speed, setSpeed] = useState<LiveSolverSpeed>(1);
  const [plan, setPlan] = useState<ExecutionPlan | null>(null);
  const [snapshot, setSnapshot] = useState<LiveRunnerSnapshot>(() =>
    createIdleSnapshot(null, ownerId, workspaceId),
  );
  const [manualWorkbook, setManualWorkbook] = useState<WorkbookModel | null>(null);
  const [isGenerating, setIsGenerating] = useState(false);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [explanationDepth, setExplanationDepth] = useState<'simple' | 'technical'>('simple');
  const [inspectedRecordId, setInspectedRecordId] = useState<string | null>(null);
  const [feedTab, setFeedTab] = useState<'steps' | 'audit' | 'console'>('steps');
  const [focusCellRequest, setFocusCellRequest] = useState<{
    sheetName: string;
    cellRef: string;
    nonce: number;
  } | null>(null);

  const runnerRef = useRef<HumanPacedStepRunner | null>(null);
  const mountedRef = useRef(true);
  const requestSeqRef = useRef(0);
  const inFlightRef = useRef(false);

  const destroyRunner = useCallback(() => {
    if (runnerRef.current) {
      runnerRef.current.destroy();
      runnerRef.current = null;
    }
  }, []);

  useEffect(() => {
    mountedRef.current = true;
    return () => {
      mountedRef.current = false;
      requestSeqRef.current += 1;
      destroyRunner();
    };
  }, [destroyRunner]);

  const activeWorkbook = manualWorkbook || snapshot.workbook;

  const stepPlanCompat = useMemo(
    () => (plan ? livePlanToStepExecutionPlan(plan, question, DEFAULT_SHEET_NAME) : null),
    [plan, question],
  );

  const currentLiveRecord = useMemo<ExecutedCellRecord | null>(() => {
    if (snapshot.records.length === 0) return null;
    if (inspectedRecordId) {
      const found = snapshot.records.find((r) => r.id === inspectedRecordId);
      if (found) return found;
    }
    const idx = Math.min(snapshot.currentStepIndex, snapshot.records.length - 1);
    return snapshot.records[Math.max(0, idx)] || null;
  }, [snapshot.records, snapshot.currentStepIndex, inspectedRecordId]);

  const gridHighlights = useMemo<GridExecutionHighlights>(() => {
    const completedRefs = new Set<string>();
    const pendingRefs = new Set<string>();
    const failedRefs = new Set<string>();
    for (const r of snapshot.records) {
      if (r.status === 'completed') completedRefs.add(r.cellRef);
      else if (r.status === 'failed') failedRefs.add(r.cellRef);
      else pendingRefs.add(r.cellRef);
    }
    return {
      sheetName: DEFAULT_SHEET_NAME,
      activeCellRef: snapshot.aiActiveCell,
      completedRefs,
      pendingRefs,
      failedRefs,
    };
  }, [snapshot.records, snapshot.aiActiveCell]);

  const phaseLabel = useMemo(() => {
    if (snapshot.subPhase === 'announcing') return 'AI focusing...';
    if (snapshot.subPhase === 'typing') return 'AI typing...';
    if (snapshot.subPhase === 'committing') return 'Evaluating...';
    return 'AI typing...';
  }, [snapshot.subPhase]);

  const phaseStatusText = useMemo(() => {
    if (snapshot.subPhase === 'announcing' && snapshot.aiActiveCell) {
      return `Focusing ${snapshot.aiActiveCell}`;
    }
    if (snapshot.subPhase === 'typing' && snapshot.aiActiveCell) {
      return `Typing into ${snapshot.aiActiveCell}`;
    }
    if (snapshot.subPhase === 'committing' && snapshot.aiActiveCell) {
      return `Evaluating ${snapshot.aiActiveCell}`;
    }
    if (snapshot.status === 'paused') return 'Paused';
    if (snapshot.status === 'completed') return 'Solved & Verified';
    if (plan) return 'Ready to Play';
    return 'Idle Sandbox';
  }, [snapshot.subPhase, snapshot.aiActiveCell, snapshot.status, plan]);

  const evaluatedAnswer = useMemo(() => {
    if (!plan || snapshot.status !== 'completed') return null;
    const coords = refToCellCoords(plan.finalAnswerCell);
    if (!coords) return null;
    const sheet = activeWorkbook.sheets.find((s) => s.name === DEFAULT_SHEET_NAME) || activeWorkbook.sheets[0];
    if (!sheet) return null;
    const evalRes = evaluateWorkbook(activeWorkbook.sheets);
    const computed = evalRes.sheets[sheet.name]?.computedRows?.[coords.row]?.[coords.col];
    const style =
      sheet.cellStyles?.[plan.finalAnswerCell] ||
      sheet.cellStyles?.[`${coords.row}:${coords.col}`];
    const fallbackRecord = snapshot.records.find((r) => r.cellRef === plan.finalAnswerCell);
    const rawVal = computed !== undefined ? computed : (fallbackRecord?.actualOutput ?? null);
    const display =
      rawVal !== null && rawVal !== undefined
        ? formatCellDisplay(rawVal, style)
        : '—';
    return {
      cellRef: plan.finalAnswerCell,
      display,
    };
  }, [plan, snapshot.status, snapshot.records, activeWorkbook]);

  const handleSelectCell = useCallback(
    (sheetName: string, cellRef: string, recordId?: string) => {
      if (recordId) {
        setInspectedRecordId(recordId);
      }
      setFocusCellRequest({
        sheetName: sheetName || DEFAULT_SHEET_NAME,
        cellRef,
        nonce: Date.now(),
      });
    },
    [],
  );

  const handleSolveStepByStep = async (e?: React.FormEvent) => {
    if (e) e.preventDefault();
    if (inFlightRef.current) return;
    const trimmed = question.trim();
    if (!trimmed) {
      setErrorMessage('Enter a spreadsheet question, word problem, or dataset first.');
      return;
    }

    const seq = ++requestSeqRef.current;
    inFlightRef.current = true;
    destroyRunner();
    setIsGenerating(true);
    setErrorMessage(null);
    setManualWorkbook(null);
    setInspectedRecordId(null);

    try {
      const generatedPlan = await generateLiveExecutionPlan({
        question: trimmed,
        provider: aiProvider,
        model: aiModel,
      });
      if (!mountedRef.current || seq !== requestSeqRef.current) return;
      if (!generatedPlan || !Array.isArray(generatedPlan.steps) || generatedPlan.steps.length === 0) {
        throw new Error('Execution plan must include at least one atomic step.');
      }
      incrementAiUsage();
      setPlan(generatedPlan);

      const runner = new HumanPacedStepRunner({
        plan: generatedPlan,
        speed,
        ownerId,
        workspaceId,
        sheetName: DEFAULT_SHEET_NAME,
        onUpdate: (nextSnap) => {
          if (!mountedRef.current || seq !== requestSeqRef.current) return;
          setManualWorkbook(null);
          setSnapshot(nextSnap);
          if (nextSnap.status === 'running') {
            setInspectedRecordId(null);
          }
        },
      });

      runnerRef.current = runner;
      setSnapshot(runner.getSnapshot());
      void runner.play();
    } catch (err) {
      if (!mountedRef.current || seq !== requestSeqRef.current) return;
      const msg = err instanceof Error ? err.message : 'Failed to generate live execution plan.';
      setErrorMessage(msg);
      addNotification({
        title: 'Live Auto-Solver Error',
        message: msg,
        type: 'error',
      });
    } finally {
      inFlightRef.current = false;
      if (mountedRef.current) {
        setIsGenerating(false);
      }
    }
  };

  const handleReset = () => {
    requestSeqRef.current += 1;
    destroyRunner();
    setPlan(null);
    setManualWorkbook(null);
    setInspectedRecordId(null);
    setErrorMessage(null);
    setFocusCellRequest(null);
    setSnapshot(createIdleSnapshot(null, ownerId, workspaceId));
  };

  const handleChangeSpeed = (nextSpeed: LiveSolverSpeed) => {
    setSpeed(nextSpeed);
    runnerRef.current?.setSpeed(nextSpeed);
  };

  const handlePlayOrResume = () => {
    const runner = runnerRef.current;
    if (!runner) return;
    if (snapshot.status === 'paused') {
      void runner.resume();
    } else {
      void runner.play();
    }
  };

  const handlePause = () => {
    runnerRef.current?.pause();
  };

  const handleStepForward = () => {
    setInspectedRecordId(null);
    runnerRef.current?.stepForward();
  };

  const handleRestart = () => {
    setInspectedRecordId(null);
    setManualWorkbook(null);
    runnerRef.current?.restart();
  };

  const handleOpenInEditor = () => {
    duplicateWorkbook({
      ...activeWorkbook,
      name: plan?.title || 'Live Auto-Solver Workbook',
      folder: 'Live Auto-Solver',
    });
    setActivePage('editor');
  };

  const handleGridChange = (nextWb: WorkbookModel) => {
    setManualWorkbook(nextWb);
  };

  return (
    <div className="space-y-4">
      <div className="flex flex-col lg:flex-row gap-5 items-start">
        {/* Left Panel (35% width): Question Input + Live Reasoning Feed */}
        <section className="w-full lg:w-[35%] shrink-0 space-y-4">
          {/* Question & Examples Card */}
          <form
            onSubmit={handleSolveStepByStep}
            className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-4 space-y-3.5"
          >
            <div className="flex items-center justify-between gap-2">
              <div className="flex items-center gap-2 min-w-0">
                <Sparkles className="w-4 h-4 text-emerald-600 dark:text-emerald-400 shrink-0" />
                <h2 className="font-display font-semibold text-sm text-slate-900 dark:text-slate-100 truncate">
                  Live Auto-Solver
                </h2>
              </div>

              <select
                aria-label="AI Engine"
                value={aiProvider === 'openai-compatible' ? 'openai-compatible' : aiModel}
                onChange={(e) => {
                  const val = e.target.value;
                  if (val === 'openai-compatible') {
                    setAiProvider('openai-compatible');
                  } else {
                    setAiProvider('gemini');
                    setAiModel(val);
                  }
                }}
                className="text-xs px-2 py-1 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-700 dark:text-slate-200 focus:outline-none focus:ring-2 focus:ring-emerald-600"
              >
                <option value="gemini-4-hydrogen">Gemini 4 Hydrogen</option>
                <option value="gemini-3.1-flash-lite">Gemini 3.1 Flash Lite</option>
                {serverHealth?.ai.openaiCompatibleConfigured && (
                  <option value="openai-compatible">
                    OpenAI ({serverHealth.ai.openaiCompatibleModel || 'Custom'})
                  </option>
                )}
              </select>
            </div>

            <div className="space-y-1.5">
              <label
                htmlFor="live-solver-question"
                className="block text-xs font-medium text-slate-700 dark:text-slate-300"
              >
                Paste any Excel problem, financial calculation, or raw CSV/table
              </label>
              <textarea
                id="live-solver-question"
                rows={4}
                value={question}
                onChange={(e) => setQuestion(e.target.value)}
                placeholder="e.g., Calculate the monthly mortgage payment and total interest for a $250,000 loan at 6% over 30 years..."
                className="w-full px-3 py-2.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-xs text-slate-900 dark:text-slate-100 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-emerald-600 resize-y"
              />
            </div>

            <div className="space-y-1.5">
              <span className="block text-[11px] font-medium text-slate-500 dark:text-slate-400">
                Try Example
              </span>
              <div className="flex flex-wrap gap-1.5">
                {EXAMPLE_PRESETS.map((preset) => (
                  <button
                    key={preset.id}
                    type="button"
                    onClick={() => {
                      setQuestion(preset.question);
                      setErrorMessage(null);
                    }}
                    className="px-2.5 py-1 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-xs font-medium text-slate-700 dark:text-slate-200 hover:border-emerald-500 hover:text-emerald-700 dark:hover:text-emerald-300 transition-colors"
                  >
                    {preset.label}
                  </button>
                ))}
              </div>
            </div>

            {errorMessage && (
              <div
                role="alert"
                className="p-3 rounded-lg border border-rose-200 dark:border-rose-900 bg-rose-50 dark:bg-rose-950/30 text-xs text-rose-700 dark:text-rose-300 space-y-2"
              >
                <div className="flex items-start gap-2">
                  <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
                  <span className="leading-relaxed">{errorMessage}</span>
                </div>
                <div className="flex justify-end">
                  <button
                    type="button"
                    disabled={isGenerating || !question.trim()}
                    onClick={() => void handleSolveStepByStep()}
                    className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-md bg-rose-600 text-white text-[11px] font-medium hover:bg-rose-700 disabled:opacity-50 transition-colors"
                  >
                    <RotateCcw className="w-3 h-3" />
                    Retry Plan Generation
                  </button>
                </div>
              </div>
            )}

            <div className="flex flex-wrap items-center gap-2 pt-0.5">
              <button
                type="submit"
                disabled={isGenerating}
                className="flex-1 inline-flex items-center justify-center gap-1.5 px-3.5 py-2 rounded-lg bg-emerald-600 text-white text-xs font-medium hover:bg-emerald-700 disabled:opacity-60 transition-colors whitespace-nowrap"
              >
                {isGenerating ? (
                  <>
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                    Planning Steps...
                  </>
                ) : (
                  <>
                    <Play className="w-3.5 h-3.5" />
                    Solve Step-by-Step
                  </>
                )}
              </button>

              <button
                type="button"
                onClick={handleReset}
                disabled={isGenerating}
                className="inline-flex items-center justify-center gap-1.5 px-3 py-2 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 disabled:opacity-50 transition-colors whitespace-nowrap"
              >
                <RotateCcw className="w-3.5 h-3.5" />
                Reset / New Question
              </button>
            </div>
          </form>

          {/* Live Thought & Cell Explanation Card */}
          <div className="space-y-3">
            <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl px-4 py-2.5 flex items-center justify-between gap-2 text-xs">
              <span className="font-semibold text-slate-800 dark:text-slate-200 truncate">
                {plan ? plan.title : 'Live Reasoning Feed'}
              </span>
              <span className="font-mono text-emerald-700 dark:text-emerald-300 tabular-nums shrink-0">
                {phaseStatusText}
              </span>
            </div>

            {plan && (
              <div className="min-h-[280px]">
                <CellExplanationPanel
                  record={currentLiveRecord}
                  totalSteps={snapshot.records.length}
                  explanationDepth={explanationDepth}
                  onChangeExplanationDepth={setExplanationDepth}
                  learningMode="watch-and-learn"
                  workbook={activeWorkbook}
                  waitingForPracticeAttempt={false}
                  onPracticePassedAndAdvance={() => undefined}
                />
              </div>
            )}

            {/* Step Feed / Audit / Execution Console Tabs */}
            <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl overflow-hidden">
              <div className="px-3 py-2 border-b border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950/60 flex items-center justify-between gap-2">
                <div className="flex items-center gap-1">
                  <button
                    type="button"
                    onClick={() => setFeedTab('steps')}
                    className={`px-2.5 py-1 rounded-md text-xs font-medium transition-colors ${
                      feedTab === 'steps'
                        ? 'bg-white dark:bg-slate-900 text-slate-900 dark:text-slate-100 shadow-xs'
                        : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-100'
                    }`}
                  >
                    Step Feed ({snapshot.records.length})
                  </button>
                  <button
                    type="button"
                    onClick={() => setFeedTab('audit')}
                    className={`px-2.5 py-1 rounded-md text-xs font-medium transition-colors ${
                      feedTab === 'audit'
                        ? 'bg-white dark:bg-slate-900 text-slate-900 dark:text-slate-100 shadow-xs'
                        : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-100'
                    }`}
                  >
                    Audit Plan
                  </button>
                  <button
                    type="button"
                    onClick={() => setFeedTab('console')}
                    className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-md text-xs font-medium transition-colors ${
                      feedTab === 'console'
                        ? 'bg-white dark:bg-slate-900 text-slate-900 dark:text-slate-100 shadow-xs'
                        : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-100'
                    }`}
                  >
                    <Terminal className="w-3 h-3" />
                    Console ({snapshot.logs.length})
                  </button>
                </div>
              </div>

              {feedTab === 'steps' && (
                <div className="max-h-72 overflow-y-auto divide-y divide-slate-100 dark:divide-slate-800/80">
                  {!plan ? (
                    <div className="p-5 text-center text-xs text-slate-500 dark:text-slate-400">
                      Submit a question or pick an example above to watch the AI construct the model cell by cell.
                    </div>
                  ) : (
                    plan.steps.map((step, idx) => {
                      const rec = snapshot.records[idx];
                      const isActive =
                        snapshot.status === 'running' && snapshot.currentStepIndex === idx;
                      const isCompleted = rec?.status === 'completed';
                      const isFailed = rec?.status === 'failed';
                      const isInspected = rec && inspectedRecordId === rec.id;

                      return (
                        <button
                          key={`${step.stepNumber}-${step.cell}`}
                          type="button"
                          onClick={() =>
                            handleSelectCell(DEFAULT_SHEET_NAME, step.cell, rec?.id)
                          }
                          className={`w-full text-left px-3.5 py-2.5 transition-colors flex items-start justify-between gap-2.5 ${
                            isActive
                              ? 'bg-emerald-50/70 dark:bg-emerald-950/35'
                              : isInspected
                                ? 'bg-slate-100 dark:bg-slate-800/70'
                                : 'hover:bg-slate-50 dark:hover:bg-slate-800/40'
                          }`}
                        >
                          <div className="min-w-0 flex-1 space-y-0.5">
                            <div className="flex items-center gap-1.5 text-xs">
                              <span className="font-mono text-slate-400 tabular-nums">
                                #{step.stepNumber}
                              </span>
                              <span className="font-mono font-semibold text-emerald-700 dark:text-emerald-300">
                                {step.cell}
                              </span>
                              <span className="font-medium text-slate-900 dark:text-slate-100 truncate">
                                {step.title}
                              </span>
                            </div>
                            <p className="text-[11px] text-slate-600 dark:text-slate-400 line-clamp-2">
                              {step.explanation}
                            </p>
                          </div>
                          <span
                            className={`text-[11px] font-mono shrink-0 tabular-nums ${
                              isFailed
                                ? 'text-rose-600 dark:text-rose-400'
                                : isCompleted
                                  ? 'text-emerald-600 dark:text-emerald-400'
                                  : isActive
                                    ? 'text-amber-600 dark:text-amber-400'
                                    : 'text-slate-400'
                            }`}
                          >
                            {isFailed
                              ? 'Error'
                              : isCompleted
                                ? rec.actualOutput !== null && rec.actualOutput !== undefined
                                  ? String(rec.actualOutput)
                                  : 'Done'
                                : isActive
                                  ? 'Active'
                                  : 'Queued'}
                          </span>
                        </button>
                      );
                    })
                  )}
                </div>
              )}

              {feedTab === 'audit' && (
                <div className="p-3">
                  {stepPlanCompat ? (
                    <ExecutionTimeline
                      plan={stepPlanCompat}
                      records={snapshot.records}
                      activeIndex={snapshot.currentStepIndex}
                      inspectedRecordId={inspectedRecordId}
                      elapsedMs={snapshot.elapsedMs}
                      workbook={activeWorkbook}
                      onInspectRecord={(rec) =>
                        handleSelectCell(rec.sheetName, rec.cellRef, rec.id)
                      }
                      onReplay={handleRestart}
                      onOpenInEditor={handleOpenInEditor}
                    />
                  ) : (
                    <p className="p-4 text-center text-xs text-slate-500">
                      Run a question to inspect the full step audit trail.
                    </p>
                  )}
                </div>
              )}

              {feedTab === 'console' && (
                <ExecutionConsole
                  logs={snapshot.logs}
                  maxHeightClass="max-h-72"
                  onSelectCell={(sheetName, cellRef) =>
                    handleSelectCell(sheetName, cellRef)
                  }
                />
              )}
            </div>
          </div>
        </section>

        {/* Right Panel (65% width): Playback Toolbar + Live Grid + Final Answer Banner */}
        <section className="w-full lg:w-[65%] min-w-0 flex-1 space-y-4">
          <StepByStepController
            variant="live-solver"
            liveSolver={{
              status: snapshot.status,
              speed,
              currentStepIndex: snapshot.currentStepIndex,
              totalSteps: plan?.steps.length ? snapshot.records.length : 0,
              elapsedMs: snapshot.elapsedMs,
              disabled: isGenerating || !plan || plan.steps.length === 0,
              onChangeSpeed: handleChangeSpeed,
              onPlay: handlePlayOrResume,
              onPause: handlePause,
              onStepForward: handleStepForward,
              onRestart: handleRestart,
            }}
          />

          <SpreadsheetGrid
            workbook={activeWorkbook}
            onChangeWorkbook={handleGridChange}
            executionHighlights={gridHighlights}
            focusCellRequest={focusCellRequest}
            aiActiveCell={snapshot.aiActiveCell}
            aiPrecedentCells={snapshot.aiPrecedentCells}
            aiAnswerCell={snapshot.aiAnswerCell}
            aiTypingText={snapshot.aiTypingText}
            aiPhaseLabel={phaseLabel}
          />

          {plan && snapshot.status === 'completed' && evaluatedAnswer && (
            <div className="bg-emerald-50/90 dark:bg-emerald-950/35 border border-emerald-200 dark:border-emerald-900 rounded-xl p-4 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-4">
              <div className="space-y-1 min-w-0">
                <div className="flex items-center gap-2 text-xs font-semibold text-emerald-800 dark:text-emerald-300">
                  <CheckCircle2 className="w-4 h-4 shrink-0" />
                  <span>Final Answer Reached</span>
                  <span aria-hidden="true">·</span>
                  <button
                    type="button"
                    onClick={() => handleSelectCell(DEFAULT_SHEET_NAME, evaluatedAnswer.cellRef)}
                    className="font-mono underline hover:no-underline"
                  >
                    Cell {evaluatedAnswer.cellRef}
                  </button>
                </div>
                <div className="flex flex-wrap items-baseline gap-2.5">
                  <span className="font-display text-xl font-bold text-slate-900 dark:text-slate-100 tabular-nums">
                    {evaluatedAnswer.display}
                  </span>
                  <span className="text-xs text-slate-700 dark:text-slate-300">
                    {plan.finalAnswerSummary}
                  </span>
                </div>
              </div>

              <div className="flex flex-wrap items-center gap-2 shrink-0">
                <button
                  type="button"
                  onClick={() => exportStepAuditToXlsx(activeWorkbook, snapshot.records)}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-emerald-300 dark:border-emerald-800 bg-white dark:bg-slate-900 text-xs font-medium text-emerald-800 dark:text-emerald-200 hover:bg-emerald-50 dark:hover:bg-slate-800 whitespace-nowrap"
                >
                  <Download className="w-3.5 h-3.5" />
                  Export .xlsx
                </button>
                <button
                  type="button"
                  onClick={handleOpenInEditor}
                  className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-lg bg-emerald-600 text-white text-xs font-medium hover:bg-emerald-700 whitespace-nowrap"
                >
                  <FileSpreadsheet className="w-3.5 h-3.5" />
                  Open in Editor
                </button>
              </div>
            </div>
          )}
        </section>
      </div>
    </div>
  );
};
