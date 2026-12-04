import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  Bot,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  HelpCircle,
  Loader2,
  Sparkles,
} from 'lucide-react';
import { useApp } from '../contexts/AppContext';
import type {
  AISpreadsheetPlan,
  ExecutedCellRecord,
  ExecutionLogEntry,
  LearningMode,
  SheetData,
  StepExecutionPlan,
  StepExecutionSessionRecord,
  StepSpeedPreset,
  WorkbookModel,
} from '../types/excel';
import { apiRequest } from '../utils/apiClient';
import { evaluateWorkbook } from '../utils/formulaEngine';
import { exportWorkbookToXlsx, normalizeSheetGrid } from '../utils/workbook';
import { analyzeSheet, buildChartSeries } from '../utils/analytics';
import { interpretAndPlanQuestion } from '../services/QuestionInterpreter';
import {
  createBlankStepWorkbook,
  createInitialExecutionRecords,
  getNextRowEndIndex,
  getNextSheetEndIndex,
} from '../services/ExecutionPlanner';
import { executeCellOperation, revertCellOperation } from '../services/CellOperationService';
import { LEARNING_MODE_META, resolveStepDelayMs } from '../services/StepExecutionEngine';
import { StepByStepController } from '../components/StepByStepController';
import { CellExplanationPanel } from '../components/CellExplanationPanel';
import { ExecutionTimeline } from '../components/ExecutionTimeline';
import { SpreadsheetGrid, type GridExecutionHighlights } from '../components/SpreadsheetGrid';
import { ExecutionConsole } from '../components/ExecutionConsole';
import { AnalyticsCharts } from '../components/AnalyticsCharts';

const STEP_SAMPLE_QUESTIONS = [
  'A small shop sells 4 products: Laptop (Qty 5, Unit Price 50,000), Phone (Qty 10, Unit Price 20,000), Tablet (Qty 8, Unit Price 15,000), Printer (Qty 4, Unit Price 12,000). Calculate total revenue for each product, total business revenue, average revenue, highest-revenue product, lowest-revenue product, and percentage contribution per product.',
  'Create a monthly department budget variance table for Engineering ($45,000 budget, $48,200 actual), Sales ($32,000 budget, $29,500 actual), Marketing ($24,000 budget, $26,100 actual), and Operations ($18,000 budget, $17,400 actual) with dollar variance, percentage variance, status flags, and total summary.',
  'Build an employee payroll calculation sheet for 4 staff: Alice (Base 4,200, Overtime 8h @ $45), Bob (Base 3,800, Overtime 4h @ $40), Carol (Base 5,100, Overtime 0h @ $50), David (Base 3,500, Overtime 10h @ $35). Compute Gross Pay, 18% Tax, 5% Retirement, Net Pay, and total payroll cost.',
  'Design an inventory reorder assessment table for 4 SKUs: SKU-101 Monitor (Stock 12, Reorder Level 20, Unit Cost 220), SKU-102 Keyboard (Stock 65, Reorder Level 25, Unit Cost 45), SKU-103 Dock (Stock 8, Reorder Level 15, Unit Cost 110), SKU-104 Webcam (Stock 30, Reorder Level 20, Unit Cost 75). Compute Stock Value, Status ("Reorder" vs "OK"), and Total Inventory Value.',
];

const INSTANT_SAMPLE_PROMPTS = [
  'Create a 3-sheet SaaS financial statement workbook (P&L, Cash Flow, KPI Summary) for 4 quarters with margin and EBITDA formulas.',
  'Build an employee payroll workbook for 10 staff with base salary, overtime hours, 18% tax, 5% retirement match, and net pay.',
  'Generate a regional sales performance tracker with units, unit price, revenue, quota attainment %, and commission tiers.',
  'Design an inventory management workbook with SKU reorder thresholds, valuation formulas, and low-stock alert status.',
  'Create a school grading spreadsheet with weighted assignments (30%), midterm (30%), final exam (40%), and letter grades.',
  'Build a project management tracker with deliverables, owners, estimated vs logged hours, completion %, and schedule health.',
];

export const AssistantPage: React.FC = () => {
  const {
    aiProvider,
    setAiProvider,
    aiModel,
    setAiModel,
    serverHealth,
    activeWorkbook,
    setActiveWorkbook,
    setActivePage,
    incrementAiUsage,
    addNotification,
    user,
    activeWorkspace,
    saveStepSession,
    replaySessionRequest,
    clearReplaySessionRequest,
    assistantPrefillQuestion,
    setAssistantPrefillQuestion,
    setFormulaLabPrefill,
  } = useApp();

  const [assistantMode, setAssistantMode] = useState<'step-by-step' | 'instant'>('step-by-step');

  // --- Autonomous Step-by-Step Solver State ---
  const [question, setQuestion] = useState(STEP_SAMPLE_QUESTIONS[0]);
  const [clarificationAnswer, setClarificationAnswer] = useState('');
  const [includeStepActiveContext, setIncludeStepActiveContext] = useState(false);
  const [isPlanning, setIsPlanning] = useState(false);
  const [stepError, setStepError] = useState('');

  const [plan, setPlan] = useState<StepExecutionPlan | null>(null);
  const [records, setRecords] = useState<ExecutedCellRecord[]>([]);
  const [stepWorkbook, setStepWorkbook] = useState<WorkbookModel | null>(null);
  const [currentIndex, setCurrentIndex] = useState(0);
  const [sessionId, setSessionId] = useState<string>('');
  const [sessionStartedAt, setSessionStartedAt] = useState<string>('');
  const [elapsedMs, setElapsedMs] = useState(0);
  const [stepStatus, setStepStatus] = useState<StepExecutionSessionRecord['status']>('idle');
  const [learningMode, setLearningMode] = useState<LearningMode>('watch-and-learn');
  const [speedPreset, setSpeedPreset] = useState<StepSpeedPreset>('normal');
  const [customDelayMs, setCustomDelayMs] = useState(2000);
  const [explanationDepth, setExplanationDepth] = useState<'simple' | 'technical'>('simple');
  const [waitingForPracticeAttempt, setWaitingForPracticeAttempt] = useState(false);
  const [inspectedRecordId, setInspectedRecordId] = useState<string | null>(null);
  const [consoleLogs, setConsoleLogs] = useState<ExecutionLogEntry[]>([]);
  const [focusCellRequest, setFocusCellRequest] = useState<{
    sheetName: string;
    cellRef: string;
    nonce: number;
  } | null>(null);

  // Refs to prevent stale closures inside timer loop
  const planRef = useRef<StepExecutionPlan | null>(plan);
  const recordsRef = useRef<ExecutedCellRecord[]>(records);
  const workbookRef = useRef<WorkbookModel | null>(stepWorkbook);
  const currentIndexRef = useRef<number>(currentIndex);
  const statusRef = useRef<StepExecutionSessionRecord['status']>(stepStatus);
  const learningModeRef = useRef<LearningMode>(learningMode);
  const speedPresetRef = useRef<StepSpeedPreset>(speedPreset);
  const customDelayMsRef = useRef<number>(customDelayMs);
  const elapsedMsRef = useRef<number>(elapsedMs);
  const timerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const mountedRef = useRef(true);
  const planRequestSeqRef = useRef(0);
  const planningInFlightRef = useRef(false);
  const sessionIdRef = useRef(sessionId);
  const sessionStartedAtRef = useRef(sessionStartedAt);

  planRef.current = plan;
  recordsRef.current = records;
  workbookRef.current = stepWorkbook;
  currentIndexRef.current = currentIndex;
  statusRef.current = stepStatus;
  learningModeRef.current = learningMode;
  speedPresetRef.current = speedPreset;
  customDelayMsRef.current = customDelayMs;
  elapsedMsRef.current = elapsedMs;
  sessionIdRef.current = sessionId;
  sessionStartedAtRef.current = sessionStartedAt;

  const clearTimer = useCallback(() => {
    if (timerRef.current) {
      clearTimeout(timerRef.current);
      timerRef.current = null;
    }
  }, []);

  useEffect(() => {
    mountedRef.current = true;
    return () => {
      mountedRef.current = false;
      planRequestSeqRef.current += 1;
      clearTimer();
    };
  }, [clearTimer]);

  // Apply prefill question from EditorPage if present
  useEffect(() => {
    if (assistantPrefillQuestion) {
      setAssistantMode('step-by-step');
      setQuestion(assistantPrefillQuestion);
      setAssistantPrefillQuestion('');
    }
  }, [assistantPrefillQuestion, setAssistantPrefillQuestion]);

  // Apply replay request from HistoryPage
  useEffect(() => {
    if (!replaySessionRequest) return;
    clearTimer();
    const replayedPlan = replaySessionRequest.plan;
    const freshRecords = createInitialExecutionRecords(replayedPlan);
    const freshWb = createBlankStepWorkbook(
      replayedPlan,
      user?.uid || 'local_user',
      activeWorkspace.id,
    );
    setAssistantMode('step-by-step');
    setQuestion(replaySessionRequest.question);
    setPlan(replayedPlan);
    setRecords(freshRecords);
    setStepWorkbook(freshWb);
    setCurrentIndex(0);
    setSessionId(`step_${Date.now()}`);
    setSessionStartedAt(new Date().toISOString());
    setElapsedMs(0);
    setStepStatus('idle');
    setWaitingForPracticeAttempt(false);
    setInspectedRecordId(freshRecords[0]?.id || null);
    setConsoleLogs([
      {
        id: `replay_init_${Date.now()}`,
        timestamp: new Date().toLocaleTimeString(),
        level: 'info',
        message: `Loaded "${replayedPlan.title}" for step-by-step replay (${freshRecords.length} operations).`,
      },
    ]);
    clearReplaySessionRequest();
  }, [replaySessionRequest, clearReplaySessionRequest, clearTimer, user?.uid, activeWorkspace.id]);

  const persistCurrentSession = useCallback(
    (
      nextStatus: StepExecutionSessionRecord['status'],
      nextRecords: ExecutedCellRecord[],
      nextIdx: number,
      nextElapsed: number,
      recordCloud = false,
    ) => {
      const currentPlan = planRef.current;
      if (!currentPlan || !workbookRef.current) return;
      const nowIso = new Date().toISOString();
      const sessionObj: StepExecutionSessionRecord = {
        id: sessionIdRef.current || `step_${Date.now()}`,
        question: currentPlan.question,
        plan: currentPlan,
        records: nextRecords,
        currentIndex: nextIdx,
        status: nextStatus,
        learningMode: learningModeRef.current,
        speedPreset: speedPresetRef.current,
        customDelayMs: customDelayMsRef.current,
        explanationDepth,
        startedAt: sessionStartedAtRef.current || nowIso,
        updatedAt: nowIso,
        elapsedMs: nextElapsed,
        workbookId: workbookRef.current.id,
      };
      void saveStepSession(sessionObj, recordCloud);
    },
    [explanationDepth, saveStepSession],
  );

  const requestGridFocus = useCallback((sheetName: string, cellRef: string) => {
    setFocusCellRequest({ sheetName, cellRef, nonce: Date.now() + Math.random() });
  }, []);

  const executeRangeSynchronously = useCallback(
    (endIndexInclusive: number, markCompletedIfDone = true) => {
      const currentWb = workbookRef.current;
      const currentRecords = [...recordsRef.current];
      let idx = currentIndexRef.current;
      if (!currentWb || idx >= currentRecords.length) return;

      let workingWb = currentWb;
      const newLogs: ExecutionLogEntry[] = [];
      let totalAddedMs = 0;
      let lastExecuted: ExecutedCellRecord | null = null;

      const limit = Math.min(endIndexInclusive, currentRecords.length - 1);
      while (idx <= limit) {
        const res = executeCellOperation(workingWb, currentRecords[idx]);
        workingWb = res.nextWorkbook;
        currentRecords[idx] = res.record;
        newLogs.push(res.log);
        totalAddedMs += res.record.durationMs || 1;
        lastExecuted = res.record;
        idx += 1;
      }

      const doneAll = idx >= currentRecords.length;
      const nextStatus: StepExecutionSessionRecord['status'] =
        doneAll && markCompletedIfDone
          ? 'completed'
          : statusRef.current === 'idle'
            ? 'paused'
            : statusRef.current;

      const nextElapsed = elapsedMsRef.current + totalAddedMs;
      workbookRef.current = workingWb;
      recordsRef.current = currentRecords;
      currentIndexRef.current = idx;
      statusRef.current = nextStatus;
      elapsedMsRef.current = nextElapsed;

      setStepWorkbook(workingWb);
      setRecords(currentRecords);
      setCurrentIndex(idx);
      setElapsedMs(nextElapsed);
      setStepStatus(nextStatus);
      setWaitingForPracticeAttempt(false);
      if (lastExecuted) {
        setInspectedRecordId(lastExecuted.id);
        requestGridFocus(lastExecuted.sheetName, lastExecuted.cellRef);
      }
      setConsoleLogs((prev) => [...newLogs.reverse(), ...prev].slice(0, 250));

      if (doneAll) {
        persistCurrentSession('completed', currentRecords, idx, nextElapsed, true);
        addNotification({
          title: 'Step-by-Step Solution Complete',
          message: `Completed all ${currentRecords.length} operations.`,
          type: 'success',
        });
      }
    },
    [requestGridFocus, persistCurrentSession, addNotification],
  );

  const scheduleNextAutonomousTick = useCallback(() => {
    clearTimer();
    if (statusRef.current !== 'running') return;

    const currentRecords = recordsRef.current;
    const idx = currentIndexRef.current;
    if (idx >= currentRecords.length) {
      statusRef.current = 'completed';
      setStepStatus('completed');
      persistCurrentSession('completed', currentRecords, idx, elapsedMsRef.current, true);
      return;
    }

    const nextOp = currentRecords[idx];
    const mode = learningModeRef.current;

    // Pause before formula cells in Guided Learning & Independent Practice modes
    if (
      (mode === 'guided-learning' || mode === 'independent-practice') &&
      nextOp.operationType === 'enter-formula' &&
      nextOp.status === 'pending'
    ) {
      statusRef.current = 'paused';
      setStepStatus('paused');
      setWaitingForPracticeAttempt(true);
      setInspectedRecordId(nextOp.id);
      if (workbookRef.current && workbookRef.current.activeSheet !== nextOp.sheetName) {
        const switched = { ...workbookRef.current, activeSheet: nextOp.sheetName };
        workbookRef.current = switched;
        setStepWorkbook(switched);
      }
      requestGridFocus(nextOp.sheetName, nextOp.cellRef);
      setConsoleLogs((prev) => [
        {
          id: `practice_pause_${Date.now()}_${nextOp.sequence}`,
          timestamp: new Date().toLocaleTimeString(),
          level: 'info',
          sheetName: nextOp.sheetName,
          cellRef: nextOp.cellRef,
          message: `Tutor paused at ${nextOp.sheetName}!${nextOp.cellRef} for your formula attempt (${LEARNING_MODE_META[mode].shortLabel}).`,
        },
        ...prev.slice(0, 249),
      ]);
      return;
    }

    const delayMs = resolveStepDelayMs(speedPresetRef.current, customDelayMsRef.current);

    if (delayMs === 0) {
      // Instant completion mode: execute remaining operations up to next practice gate or end
      let targetIdx = idx;
      if (mode === 'guided-learning' || mode === 'independent-practice') {
        while (
          targetIdx + 1 < currentRecords.length &&
          currentRecords[targetIdx + 1].operationType !== 'enter-formula'
        ) {
          targetIdx += 1;
        }
      } else {
        targetIdx = currentRecords.length - 1;
      }
      executeRangeSynchronously(targetIdx, true);
      if (statusRef.current === 'running') {
        timerRef.current = setTimeout(scheduleNextAutonomousTick, 20);
      }
      return;
    }

    timerRef.current = setTimeout(() => {
      if (statusRef.current !== 'running') return;
      executeRangeSynchronously(currentIndexRef.current, true);
      if (statusRef.current === 'running') {
        scheduleNextAutonomousTick();
      }
    }, delayMs);
  }, [clearTimer, executeRangeSynchronously, persistCurrentSession, requestGridFocus]);

  const handlePlanQuestion = async (e?: React.FormEvent, withClarification = false) => {
    if (e) e.preventDefault();
    if (planningInFlightRef.current || !question.trim()) return;

    const seq = ++planRequestSeqRef.current;
    planningInFlightRef.current = true;
    clearTimer();
    setIsPlanning(true);
    setStepError('');
    setStepStatus('planning');
    setWaitingForPracticeAttempt(false);

    try {
      const nextPlan = await interpretAndPlanQuestion({
        question,
        clarificationAnswer: withClarification ? clarificationAnswer : undefined,
        activeWorkbook,
        includeActiveContext: includeStepActiveContext,
        provider: aiProvider,
        model: aiModel,
      });
      if (!mountedRef.current || seq !== planRequestSeqRef.current) return;

      incrementAiUsage();
      setPlan(nextPlan);
      planRef.current = nextPlan;

      if (nextPlan.interpretation.needsClarification && !withClarification) {
        setStepStatus('awaiting-clarification');
        statusRef.current = 'awaiting-clarification';
        setRecords([]);
        setStepWorkbook(null);
        return;
      }

      const initialRecords = createInitialExecutionRecords(nextPlan);
      const blankWb = createBlankStepWorkbook(
        nextPlan,
        user?.uid || 'local_user',
        activeWorkspace.id,
      );
      const nowIso = new Date().toISOString();
      const newSessionId = `step_${Date.now()}`;

      setRecords(initialRecords);
      recordsRef.current = initialRecords;
      setStepWorkbook(blankWb);
      workbookRef.current = blankWb;
      setCurrentIndex(0);
      currentIndexRef.current = 0;
      setSessionId(newSessionId);
      sessionIdRef.current = newSessionId;
      setSessionStartedAt(nowIso);
      sessionStartedAtRef.current = nowIso;
      setElapsedMs(0);
      elapsedMsRef.current = 0;
      setInspectedRecordId(initialRecords[0]?.id || null);
      setConsoleLogs([
        {
          id: `plan_ready_${Date.now()}`,
          timestamp: new Date().toLocaleTimeString(),
          level: 'info',
          message: `Execution plan ready: ${initialRecords.length} atomic cell operation(s) across ${nextPlan.interpretation.requiredWorksheets.join(', ')}.`,
        },
      ]);

      // Auto-start autonomous step-by-step execution immediately after planning!
      setStepStatus('running');
      statusRef.current = 'running';
      scheduleNextAutonomousTick();
    } catch (err) {
      if (!mountedRef.current || seq !== planRequestSeqRef.current) return;
      setStepStatus('error');
      statusRef.current = 'error';
      setStepError(err instanceof Error ? err.message : 'Failed to interpret question.');
    } finally {
      planningInFlightRef.current = false;
      if (mountedRef.current) {
        setIsPlanning(false);
      }
    }
  };

  // Transport & Granularity Handlers
  const handleStart = () => {
    if (!plan || currentIndexRef.current >= recordsRef.current.length) return;
    setWaitingForPracticeAttempt(false);
    setStepStatus('running');
    statusRef.current = 'running';
    scheduleNextAutonomousTick();
  };

  const handlePause = () => {
    clearTimer();
    setStepStatus('paused');
    statusRef.current = 'paused';
    persistCurrentSession('paused', recordsRef.current, currentIndexRef.current, elapsedMsRef.current, false);
  };

  const handleResume = () => {
    if (!plan || currentIndexRef.current >= recordsRef.current.length) return;
    // If paused on a practice formula gate, execute that formula cell first when user clicks Resume/Execute
    if (waitingForPracticeAttempt) {
      executeRangeSynchronously(currentIndexRef.current, false);
      if (currentIndexRef.current >= recordsRef.current.length) return;
    }
    setWaitingForPracticeAttempt(false);
    setStepStatus('running');
    statusRef.current = 'running';
    scheduleNextAutonomousTick();
  };

  const handleStop = () => {
    clearTimer();
    setWaitingForPracticeAttempt(false);
    setStepStatus('stopped');
    statusRef.current = 'stopped';
    persistCurrentSession('stopped', recordsRef.current, currentIndexRef.current, elapsedMsRef.current, true);
  };

  const handleRestart = () => {
    if (!plan) return;
    clearTimer();
    const freshRecords = createInitialExecutionRecords(plan);
    const freshWb = createBlankStepWorkbook(plan, user?.uid || 'local_user', activeWorkspace.id);
    setRecords(freshRecords);
    recordsRef.current = freshRecords;
    setStepWorkbook(freshWb);
    workbookRef.current = freshWb;
    setCurrentIndex(0);
    currentIndexRef.current = 0;
    setElapsedMs(0);
    elapsedMsRef.current = 0;
    setWaitingForPracticeAttempt(false);
    setStepStatus('idle');
    statusRef.current = 'idle';
    setInspectedRecordId(freshRecords[0]?.id || null);
    setConsoleLogs([
      {
        id: `restart_${Date.now()}`,
        timestamp: new Date().toLocaleTimeString(),
        level: 'info',
        message: 'Workbook reset to initial state for step-by-step replay.',
      },
    ]);
  };

  const handlePrevStep = () => {
    clearTimer();
    if (currentIndexRef.current <= 0 || !workbookRef.current) return;
    const targetIdx = currentIndexRef.current - 1;
    const updatedRecords = [...recordsRef.current];
    const targetRec = updatedRecords[targetIdx];
    const { nextWorkbook, revertedRecord } = revertCellOperation(workbookRef.current, targetRec);
    updatedRecords[targetIdx] = revertedRecord;

    workbookRef.current = nextWorkbook;
    recordsRef.current = updatedRecords;
    currentIndexRef.current = targetIdx;
    statusRef.current = 'paused';

    setStepWorkbook(nextWorkbook);
    setRecords(updatedRecords);
    setCurrentIndex(targetIdx);
    setStepStatus('paused');
    setWaitingForPracticeAttempt(false);
    setInspectedRecordId(revertedRecord.id);
    requestGridFocus(revertedRecord.sheetName, revertedRecord.cellRef);
    setConsoleLogs((prev) => [
      {
        id: `revert_${Date.now()}`,
        timestamp: new Date().toLocaleTimeString(),
        level: 'warn',
        sheetName: revertedRecord.sheetName,
        cellRef: revertedRecord.cellRef,
        message: `Reverted Step ${revertedRecord.sequence} (${revertedRecord.sheetName}!${revertedRecord.cellRef}).`,
      },
      ...prev.slice(0, 249),
    ]);
  };

  const handleNextOrOneCell = () => {
    clearTimer();
    if (currentIndexRef.current >= recordsRef.current.length) return;
    executeRangeSynchronously(currentIndexRef.current, true);
  };

  const handleExecuteOneRow = () => {
    clearTimer();
    if (currentIndexRef.current >= recordsRef.current.length) return;
    const endIdx = getNextRowEndIndex(recordsRef.current, currentIndexRef.current);
    executeRangeSynchronously(endIdx, true);
  };

  const handleExecuteOneSheet = () => {
    clearTimer();
    if (currentIndexRef.current >= recordsRef.current.length) return;
    const endIdx = getNextSheetEndIndex(recordsRef.current, currentIndexRef.current);
    executeRangeSynchronously(endIdx, true);
  };

  const handleCompleteAll = () => {
    clearTimer();
    if (currentIndexRef.current >= recordsRef.current.length) return;
    executeRangeSynchronously(recordsRef.current.length - 1, true);
  };

  const handleChangeLearningMode = (mode: LearningMode) => {
    setLearningMode(mode);
    learningModeRef.current = mode;
    setExplanationDepth(LEARNING_MODE_META[mode].defaultExplanation);
    if (mode === 'exam-solver') {
      setSpeedPreset('fast');
      speedPresetRef.current = 'fast';
    }
  };

  const handleInspectRecord = (rec: ExecutedCellRecord) => {
    setInspectedRecordId(rec.id);
    if (stepWorkbook && stepWorkbook.activeSheet !== rec.sheetName) {
      const switched = { ...stepWorkbook, activeSheet: rec.sheetName };
      setStepWorkbook(switched);
      workbookRef.current = switched;
    }
    requestGridFocus(rec.sheetName, rec.cellRef);
  };

  const handleSelectConsoleCell = (sheetName: string, cellRef: string) => {
    const matched = records.find((r) => r.sheetName === sheetName && r.cellRef === cellRef);
    if (matched) setInspectedRecordId(matched.id);
    if (stepWorkbook && stepWorkbook.activeSheet !== sheetName) {
      const switched = { ...stepWorkbook, activeSheet: sheetName };
      setStepWorkbook(switched);
      workbookRef.current = switched;
    }
    requestGridFocus(sheetName, cellRef);
  };

  const inspectedRecord = useMemo(() => {
    if (records.length === 0) return null;
    if (inspectedRecordId) {
      const found = records.find((r) => r.id === inspectedRecordId);
      if (found) return found;
    }
    return records[Math.min(currentIndex, records.length - 1)] || null;
  }, [records, inspectedRecordId, currentIndex]);

  const executionHighlights: GridExecutionHighlights | undefined = useMemo(() => {
    if (!stepWorkbook || records.length === 0) return undefined;
    const activeSheet = stepWorkbook.activeSheet;
    const completedRefs = new Set<string>();
    const pendingRefs = new Set<string>();
    const failedRefs = new Set<string>();

    for (const rec of records) {
      if (rec.sheetName !== activeSheet || rec.operationType === 'create-sheet') continue;
      if (rec.status === 'completed') completedRefs.add(rec.cellRef);
      else if (rec.status === 'failed') failedRefs.add(rec.cellRef);
      else pendingRefs.add(rec.cellRef);
    }

    const activeRec = records[currentIndex];
    const activeCellRef =
      activeRec && activeRec.sheetName === activeSheet && activeRec.operationType !== 'create-sheet'
        ? activeRec.cellRef
        : inspectedRecord && inspectedRecord.sheetName === activeSheet
          ? inspectedRecord.cellRef
          : null;

    return {
      sheetName: activeSheet,
      activeCellRef,
      completedRefs,
      pendingRefs,
      failedRefs,
    };
  }, [stepWorkbook, records, currentIndex, inspectedRecord]);

  const suggestedChartPoints = useMemo(() => {
    if (!plan?.chartSuggestion || !stepWorkbook) return [];
    const targetSheet = stepWorkbook.sheets.find((s) => s.name === plan.chartSuggestion?.sheetName);
    if (!targetSheet) return [];
    const report = analyzeSheet(targetSheet);
    return buildChartSeries(report, plan.chartSuggestion.labelCol, plan.chartSuggestion.valueCol, 12);
  }, [plan, stepWorkbook]);

  // --- Legacy Instant Architecture Mode State (Preserved Completely) ---
  const [instruction, setInstruction] = useState(INSTANT_SAMPLE_PROMPTS[0]);
  const [includeActiveContext, setIncludeActiveContext] = useState(false);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState('');
  const [instantPlan, setInstantPlan] = useState<AISpreadsheetPlan | null>(null);
  const [generatedWorkbook, setGeneratedWorkbook] = useState<WorkbookModel | null>(null);

  const buildWorkbookFromPlan = (p: AISpreadsheetPlan): WorkbookModel => {
    const sheets: SheetData[] = p.sheets.map((s, idx) => {
      const allRows = [s.headers, ...s.rows].map((r) =>
        r.map((cell) => {
          if (typeof cell === 'string' && !cell.startsWith('=') && /^-?\d+(\.\d+)?$/.test(cell.trim())) {
            return Number(cell.trim());
          }
          return cell;
        }),
      );
      return normalizeSheetGrid(
        {
          id: `ai_sheet_${idx + 1}_${Date.now()}`,
          name: s.name.slice(0, 31) || `Sheet${idx + 1}`,
          rows: allRows,
          colWidths: {},
          rowHeights: {},
          cellStyles: {},
          frozenRows: 1,
          frozenCols: 0,
        },
        Math.max(allRows.length + 4, 20),
        Math.max(s.headers.length, 8),
      );
    });

    const now = new Date().toISOString();
    return {
      id: `wb_ai_${Date.now()}`,
      name: p.title || 'AI Generated Workbook',
      folder: 'AI Generated',
      description: p.summary,
      workspaceId: activeWorkspace.id,
      ownerId: user?.uid || 'local_user',
      activeSheet: sheets[0]?.name || 'Sheet1',
      sheets,
      editorIds: [],
      viewerIds: [],
      versionCount: 1,
      createdAt: now,
      updatedAt: now,
    };
  };

  const handleGenerateInstant = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!instruction.trim()) return;
    setLoading(true);
    setError('');

    try {
      const workbookContext = includeActiveContext
        ? `Workbook: ${activeWorkbook.name}\nSheets: ${activeWorkbook.sheets
            .map((s) => `${s.name} (Headers: ${JSON.stringify(s.rows[0] || [])})`)
            .join('; ')}`
        : undefined;

      const res = await apiRequest<AISpreadsheetPlan>('/api/ai/spreadsheet-assistant', {
        method: 'POST',
        body: {
          instruction,
          workbookContext,
          provider: aiProvider,
          model: aiModel,
        },
      });

      const wb = buildWorkbookFromPlan(res);
      setInstantPlan(res);
      setGeneratedWorkbook(wb);
      incrementAiUsage();
      addNotification({
        title: 'Workbook Designed',
        message: `Generated "${wb.name}" with ${wb.sheets.length} sheet(s).`,
        type: 'success',
      });
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to generate spreadsheet.');
    } finally {
      setLoading(false);
    }
  };

  const evalStats = useMemo(
    () => (generatedWorkbook ? evaluateWorkbook(generatedWorkbook.sheets) : null),
    [generatedWorkbook],
  );

  return (
    <div className="space-y-6">
      {/* Header + Mode Switch + Provider Config */}
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-6 space-y-5">
        <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
          <div>
            <h2 className="font-display text-lg font-semibold text-slate-900 dark:text-slate-100">
              {assistantMode === 'step-by-step'
                ? 'Autonomous Step-by-Step Excel Solver & Tutor'
                : 'AI Spreadsheet Architect (Instant Generation)'}
            </h2>
            <p className="text-sm text-slate-500 dark:text-slate-400">
              {assistantMode === 'step-by-step'
                ? 'Interprets any Excel problem, builds an atomic plan, and constructs the workbook cell by cell with HyperFormula verification and live explanations.'
                : 'Describe a multi-sheet workbook, financial model, or analysis task in plain English for immediate workbook creation.'}
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2 text-xs">
            <div className="flex items-center gap-1 p-1 rounded-lg bg-slate-100 dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
              <button
                type="button"
                onClick={() => setAssistantMode('step-by-step')}
                className={`px-3 py-1 rounded-md font-medium transition-colors ${
                  assistantMode === 'step-by-step'
                    ? 'bg-white dark:bg-slate-800 text-emerald-700 dark:text-emerald-300 shadow-xs'
                    : 'text-slate-600 dark:text-slate-400'
                }`}
              >
                Step-by-Step Tutor
              </button>
              <button
                type="button"
                onClick={() => setAssistantMode('instant')}
                className={`px-3 py-1 rounded-md font-medium transition-colors ${
                  assistantMode === 'instant'
                    ? 'bg-white dark:bg-slate-800 text-slate-900 dark:text-slate-100 shadow-xs'
                    : 'text-slate-600 dark:text-slate-400'
                }`}
              >
                Instant Architect
              </button>
            </div>

            <select
              aria-label="AI Provider"
              value={aiProvider}
              onChange={(e) => setAiProvider(e.target.value as 'gemini' | 'openai-compatible')}
              className="px-2.5 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-800 dark:text-slate-200"
            >
              <option value="gemini">Google Gemini (Primary)</option>
              <option value="openai-compatible" disabled={!serverHealth?.ai.openaiCompatibleConfigured}>
                OpenAI-Compatible {serverHealth?.ai.openaiCompatibleConfigured ? '' : '(Not Configured)'}
              </option>
            </select>

            {aiProvider === 'gemini' && (
              <select
                aria-label="Gemini Model"
                value={aiModel}
                onChange={(e) => setAiModel(e.target.value)}
                className="px-2.5 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-800 dark:text-slate-200"
              >
                <option value="gemini-4-hydrogen">gemini-4-hydrogen</option>
                <option value="gemini-3.1-flash-lite">gemini-3.1-flash-lite</option>
              </select>
            )}
          </div>
        </div>

        {/* Step-by-Step Question Submission Form */}
        {assistantMode === 'step-by-step' ? (
          <div className="space-y-4">
            <form onSubmit={(e) => void handlePlanQuestion(e, false)} className="space-y-4">
              <textarea
                rows={4}
                value={question}
                onChange={(e) => setQuestion(e.target.value)}
                placeholder="Paste any Excel problem, financial table, examination question, or business scenario..."
                className="w-full p-3.5 text-sm rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100 focus:outline-none focus:ring-2 focus:ring-emerald-600"
              />

              <div className="flex flex-wrap items-center justify-between gap-3">
                <label className="inline-flex items-center gap-2 text-xs text-slate-600 dark:text-slate-400 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={includeStepActiveContext}
                    onChange={(e) => setIncludeStepActiveContext(e.target.checked)}
                    className="rounded border-slate-300 text-emerald-600 focus:ring-emerald-600"
                  />
                  Reference active workbook ({activeWorkbook.name})
                </label>

                <button
                  type="submit"
                  disabled={isPlanning || !question.trim()}
                  className="inline-flex items-center gap-2 px-5 py-2 rounded-lg bg-emerald-600 text-white text-sm font-medium hover:bg-emerald-700 disabled:opacity-50 transition-colors"
                >
                  {isPlanning ? <Loader2 className="w-4 h-4 animate-spin" /> : <Sparkles className="w-4 h-4" />}
                  {isPlanning ? 'Interpreting & Planning Steps...' : 'Interpret & Solve Step-by-Step'}
                </button>
              </div>
            </form>

            <div className="space-y-2">
              <p className="text-xs font-medium text-slate-500 dark:text-slate-400">
                Quick Excel Problem Presets
              </p>
              <div className="grid grid-cols-1 md:grid-cols-2 gap-2">
                {STEP_SAMPLE_QUESTIONS.map((sample, idx) => (
                  <button
                    key={idx}
                    type="button"
                    onClick={() => setQuestion(sample)}
                    className="text-left p-2.5 rounded-lg border border-slate-200 dark:border-slate-800 hover:bg-slate-50 dark:hover:bg-slate-800/50 text-xs text-slate-600 dark:text-slate-300 line-clamp-2 transition-colors"
                  >
                    {idx === 0 ? 'Acceptance Test (Shop Sales Revenue): ' : ''}
                    {sample}
                  </button>
                ))}
              </div>
            </div>

            {stepError && (
              <div className="p-3.5 rounded-lg bg-rose-50 dark:bg-rose-950/30 border border-rose-200 dark:border-rose-900 text-xs text-rose-700 dark:text-rose-300 flex items-start gap-2">
                <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
                <span>{stepError}</span>
              </div>
            )}
          </div>
        ) : (
          /* Instant Workbook Generator Form (Preserved) */
          <div className="space-y-4">
            <form onSubmit={handleGenerateInstant} className="space-y-4">
              <textarea
                rows={4}
                value={instruction}
                onChange={(e) => setInstruction(e.target.value)}
                placeholder="Describe the sheets, columns, calculations, and structure you want..."
                className="w-full p-3.5 text-sm rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100 focus:outline-none focus:ring-2 focus:ring-emerald-600"
              />

              <div className="flex flex-wrap items-center justify-between gap-3">
                <label className="inline-flex items-center gap-2 text-xs text-slate-600 dark:text-slate-400 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={includeActiveContext}
                    onChange={(e) => setIncludeActiveContext(e.target.checked)}
                    className="rounded border-slate-300 text-emerald-600 focus:ring-emerald-600"
                  />
                  Include active workbook headers ({activeWorkbook.name}) as context
                </label>

                <button
                  type="submit"
                  disabled={loading || !instruction.trim()}
                  className="inline-flex items-center gap-2 px-5 py-2 rounded-lg bg-emerald-600 text-white text-sm font-medium hover:bg-emerald-700 disabled:opacity-50 transition-colors"
                >
                  {loading ? <Loader2 className="w-4 h-4 animate-spin" /> : <Bot className="w-4 h-4" />}
                  {loading ? 'Designing Workbook...' : 'Generate Workbook'}
                </button>
              </div>
            </form>

            <div className="space-y-2">
              <p className="text-xs font-medium text-slate-500 dark:text-slate-400">Example Prompts</p>
              <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-2">
                {INSTANT_SAMPLE_PROMPTS.map((p, idx) => (
                  <button
                    key={idx}
                    type="button"
                    onClick={() => setInstruction(p)}
                    className="text-left p-2.5 rounded-lg border border-slate-200 dark:border-slate-800 hover:bg-slate-50 dark:hover:bg-slate-800/50 text-xs text-slate-600 dark:text-slate-300 line-clamp-2 transition-colors"
                  >
                    {p}
                  </button>
                ))}
              </div>
            </div>

            {error && (
              <div className="p-3.5 rounded-lg bg-rose-50 dark:bg-rose-950/30 border border-rose-200 dark:border-rose-900 text-xs text-rose-700 dark:text-rose-300">
                {error}
              </div>
            )}
          </div>
        )}
      </div>

      {/* Step-by-Step Clarification Prompt if Essential Data is Missing */}
      {assistantMode === 'step-by-step' &&
        stepStatus === 'awaiting-clarification' &&
        plan && (
          <div className="bg-white dark:bg-slate-900 border border-amber-300 dark:border-amber-800 rounded-xl p-6 space-y-4">
            <div className="flex items-start gap-3">
              <HelpCircle className="w-5 h-5 text-amber-600 dark:text-amber-400 shrink-0 mt-0.5" />
              <div className="space-y-2 flex-1">
                <h3 className="font-display text-base font-semibold text-slate-900 dark:text-slate-100">
                  Clarification Needed Before Cell-by-Cell Execution
                </h3>
                <p className="text-xs text-slate-600 dark:text-slate-400">
                  {plan.interpretation.taskSummary}
                </p>
                {plan.interpretation.clarificationQuestions.length > 0 && (
                  <ul className="list-disc pl-5 text-xs text-slate-800 dark:text-slate-200 space-y-1">
                    {plan.interpretation.clarificationQuestions.map((q, idx) => (
                      <li key={idx}>{q}</li>
                    ))}
                  </ul>
                )}
              </div>
            </div>

            <div className="flex flex-col sm:flex-row gap-2">
              <input
                type="text"
                value={clarificationAnswer}
                onChange={(e) => setClarificationAnswer(e.target.value)}
                placeholder="Provide the missing details or assumptions..."
                className="flex-1 px-3 py-2 text-xs rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
              />
              <button
                type="button"
                onClick={() => void handlePlanQuestion(undefined, true)}
                disabled={isPlanning || !clarificationAnswer.trim()}
                className="px-4 py-2 rounded-lg bg-emerald-600 text-white text-xs font-medium hover:bg-emerald-700 disabled:opacity-50"
              >
                Continue & Build Step-by-Step
              </button>
            </div>
          </div>
        )}

      {/* Active Step-by-Step Autonomous Workspace */}
      {assistantMode === 'step-by-step' &&
        plan &&
        stepWorkbook &&
        records.length > 0 &&
        stepStatus !== 'awaiting-clarification' && (
          <div className="space-y-5">
            <StepByStepController
              status={stepStatus}
              learningMode={learningMode}
              onChangeLearningMode={handleChangeLearningMode}
              speedPreset={speedPreset}
              onChangeSpeedPreset={(preset) => {
                setSpeedPreset(preset);
                speedPresetRef.current = preset;
              }}
              customDelayMs={customDelayMs}
              onChangeCustomDelayMs={(ms) => {
                setCustomDelayMs(ms);
                customDelayMsRef.current = ms;
              }}
              canStepPrev={currentIndex > 0}
              canStepNext={currentIndex < records.length}
              hasPending={currentIndex < records.length}
              waitingForPracticeAttempt={waitingForPracticeAttempt}
              onStart={handleStart}
              onPause={handlePause}
              onResume={handleResume}
              onStop={handleStop}
              onRestart={handleRestart}
              onPrevStep={handlePrevStep}
              onNextStep={handleNextOrOneCell}
              onExecuteOneCell={handleNextOrOneCell}
              onExecuteOneRow={handleExecuteOneRow}
              onExecuteOneSheet={handleExecuteOneSheet}
              onCompleteAll={handleCompleteAll}
            />

            {/* Split Live Workbook Grid + Tutor Explanation Panel */}
            <div className="grid grid-cols-1 xl:grid-cols-12 gap-5 items-stretch">
              <div className="xl:col-span-7 min-w-0">
                <SpreadsheetGrid
                  workbook={stepWorkbook}
                  onChangeWorkbook={(next) => {
                    setStepWorkbook(next);
                    workbookRef.current = next;
                  }}
                  onOpenInFormulaLab={(formula) => {
                    setFormulaLabPrefill(formula);
                    setActivePage('formula-lab');
                  }}
                  executionHighlights={executionHighlights}
                  focusCellRequest={focusCellRequest}
                />
              </div>

              <div className="xl:col-span-5 min-w-0">
                <CellExplanationPanel
                  record={inspectedRecord}
                  totalSteps={records.length}
                  explanationDepth={explanationDepth}
                  onChangeExplanationDepth={setExplanationDepth}
                  learningMode={learningMode}
                  workbook={stepWorkbook}
                  waitingForPracticeAttempt={waitingForPracticeAttempt}
                  onPracticePassedAndAdvance={handleNextOrOneCell}
                />
              </div>
            </div>

            {/* Optional Auto-Chart Preview once numeric series populates */}
            {plan.chartSuggestion && suggestedChartPoints.length > 0 && (
              <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-5 space-y-3">
                <div className="flex items-center justify-between">
                  <h3 className="font-display text-sm font-semibold text-slate-900 dark:text-slate-100">
                    {plan.chartSuggestion.title}
                  </h3>
                  <span className="text-xs font-mono text-slate-500 dark:text-slate-400">
                    Live Series · {plan.chartSuggestion.sheetName}
                  </span>
                </div>
                <AnalyticsCharts
                  chartType="bar"
                  title={plan.chartSuggestion.title}
                  points={suggestedChartPoints}
                />
              </div>
            )}

            <ExecutionTimeline
              plan={plan}
              records={records}
              activeIndex={currentIndex}
              inspectedRecordId={inspectedRecord?.id || null}
              elapsedMs={elapsedMs}
              workbook={stepWorkbook}
              onInspectRecord={handleInspectRecord}
              onReplay={handleRestart}
              onOpenInEditor={() => {
                setActiveWorkbook(stepWorkbook, true);
                setActivePage('editor');
              }}
            />

            <ExecutionConsole
              logs={consoleLogs}
              onClear={() => setConsoleLogs([])}
              onSelectCell={handleSelectConsoleCell}
              maxHeightClass="max-h-64"
            />
          </div>
        )}

      {/* Preserved Instant Workbook Architecture Output */}
      {assistantMode === 'instant' && instantPlan && generatedWorkbook && evalStats && (
        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-6 space-y-5">
          <div className="flex flex-col md:flex-row md:items-center md:justify-between gap-4 border-b border-slate-200 dark:border-slate-800 pb-4">
            <div>
              <h3 className="font-display text-lg font-semibold text-slate-900 dark:text-slate-100">
                {instantPlan.title}
              </h3>
              <p className="text-sm text-slate-600 dark:text-slate-400 mt-0.5">{instantPlan.summary}</p>
              <div className="flex flex-wrap items-center gap-2 text-xs text-slate-500 dark:text-slate-400 mt-2 font-mono tabular-nums">
                <span>{generatedWorkbook.sheets.length} sheet(s)</span>
                <span aria-hidden="true">·</span>
                <span>{evalStats.verifiedCount} / {evalStats.totalFormulas} verified by engine</span>
                {instantPlan.usage && (
                  <>
                    <span aria-hidden="true">·</span>
                    <span>{instantPlan.usage.model} ({instantPlan.usage.totalTokens} tokens)</span>
                  </>
                )}
              </div>
            </div>

            <div className="flex items-center gap-2 shrink-0">
              <button
                type="button"
                onClick={() => {
                  setActiveWorkbook(generatedWorkbook, true);
                  setActivePage('editor');
                }}
                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-lg bg-emerald-600 text-white text-xs font-medium hover:bg-emerald-700"
              >
                <FileSpreadsheet className="w-4 h-4" />
                Open in Editor
              </button>
              <button
                type="button"
                onClick={() => exportWorkbookToXlsx(generatedWorkbook)}
                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-800 dark:text-slate-100 hover:bg-slate-50 dark:hover:bg-slate-800"
              >
                <Download className="w-4 h-4" />
                Download .xlsx
              </button>
            </div>
          </div>

          <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
            <div className="space-y-3">
              <h4 className="text-sm font-semibold text-slate-900 dark:text-slate-100">Architecture & Logic</h4>
              <p className="text-sm text-slate-600 dark:text-slate-400 leading-relaxed">{instantPlan.explanation}</p>
              {instantPlan.auditNotes.length > 0 && (
                <ul className="space-y-1.5 text-xs text-slate-600 dark:text-slate-400">
                  {instantPlan.auditNotes.map((note, idx) => (
                    <li key={idx} className="flex items-start gap-2">
                      <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0 mt-0.5" />
                      <span>{note}</span>
                    </li>
                  ))}
                </ul>
              )}
            </div>

            <div className="space-y-3">
              <h4 className="text-sm font-semibold text-slate-900 dark:text-slate-100">Generated Worksheets</h4>
              <div className="space-y-2.5">
                {instantPlan.sheets.map((s) => (
                  <div
                    key={s.name}
                    className="p-3 rounded-lg border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950/60 space-y-1.5"
                  >
                    <div className="flex items-center justify-between text-xs font-semibold text-slate-800 dark:text-slate-200">
                      <span>{s.name}</span>
                      <span className="font-mono text-slate-500 tabular-nums">
                        {s.rows.length} rows × {s.headers.length} cols
                      </span>
                    </div>
                    <p className="text-xs text-slate-500 dark:text-slate-400">{s.description}</p>
                    {s.formulas.length > 0 && (
                      <div className="pt-1 space-y-1">
                        {s.formulas.slice(0, 4).map((f, i) => (
                          <div key={i} className="text-[11px] font-mono text-emerald-700 dark:text-emerald-300 truncate">
                            {f.cell}: {f.formula}
                          </div>
                        ))}
                      </div>
                    )}
                  </div>
                ))}
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
