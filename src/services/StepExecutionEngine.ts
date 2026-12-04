import type {
  ExecutedCellRecord,
  ExecutionLogEntry,
  ExecutionPlan,
  ExecutionPlanStep,
  LearningMode,
  LiveSolverSpeed,
  LiveSubPhase,
  StepExecutionSessionRecord,
  StepSpeedPreset,
  WorkbookModel,
} from '../types/excel';
import { evaluateSingleFormulaWithContext } from '../utils/formulaEngine';
import {
  createLiveSandboxWorkbook,
  liveStepToPlannedOperation,
} from './ExecutionPlanner';
import { executeCellOperation } from './CellOperationService';

export const SPEED_PRESET_DELAY_MS: Record<StepSpeedPreset, number> = {
  'very-slow': 5000,
  slow: 2500,
  normal: 1000,
  fast: 350,
  instant: 0,
  custom: 2000,
};

export const SPEED_PRESET_LABELS: Record<StepSpeedPreset, string> = {
  'very-slow': 'Very Slow Learning (5s)',
  slow: 'Slow Learning (2.5s)',
  normal: 'Normal Pace (1s)',
  fast: 'Fast Demonstration (0.35s)',
  instant: 'Instant Completion',
  custom: 'Custom Delay',
};

export const DELAY_PRESET_SECONDS = [1, 2, 5, 10, 15, 30] as const;

export const LEARNING_MODE_META: Record<
  LearningMode,
  { label: string; shortLabel: string; description: string; defaultExplanation: 'simple' | 'technical' }
> = {
  'watch-and-learn': {
    label: 'Mode A: Watch and Learn',
    shortLabel: 'Watch & Learn',
    description: 'Builds the workbook cell by cell with plain-language commentary on every step.',
    defaultExplanation: 'simple',
  },
  'guided-learning': {
    label: 'Mode B: Guided Learning',
    shortLabel: 'Guided Learning',
    description: 'Pauses before each formula cell so you can inspect hints or test your own formula first.',
    defaultExplanation: 'simple',
  },
  'independent-practice': {
    label: 'Mode C: Independent Practice',
    shortLabel: 'Practice Mode',
    description: 'Pauses at every formula cell for your attempt, then compares your calculation against HyperFormula.',
    defaultExplanation: 'technical',
  },
  'exam-solver': {
    label: 'Mode D: Automatic Examination Solver',
    shortLabel: 'Exam Solver',
    description: 'Completes structured multi-step tasks rapidly with verified working-out and audit report.',
    defaultExplanation: 'technical',
  },
  'formula-deep-dive': {
    label: 'Mode E: Formula Deep Dive',
    shortLabel: 'Formula Deep Dive',
    description: 'Highlights syntax, function roles, cell dependencies, calculation order, and common pitfalls.',
    defaultExplanation: 'technical',
  },
};

export function resolveStepDelayMs(speedPreset: StepSpeedPreset, customDelayMs: number): number {
  if (speedPreset === 'custom') {
    return Math.max(0, Math.min(60000, customDelayMs));
  }
  return SPEED_PRESET_DELAY_MS[speedPreset];
}

export function normalizeFormulaForCompare(raw: string): string {
  return raw.trim().replace(/\s+/g, '').replace(/\$/g, '').toUpperCase();
}

export function evaluatePracticeAttempt(
  attempt: string,
  expectedOp: ExecutedCellRecord,
  workbook: WorkbookModel,
): { matched: boolean; feedback: string; userOutput?: string } {
  const trimmed = attempt.trim();
  if (!trimmed) {
    return { matched: false, feedback: 'Enter a formula starting with "=" or the expected value first.' };
  }

  const expectedExpr = expectedOp.formula || String(expectedOp.value ?? '');
  if (normalizeFormulaForCompare(trimmed) === normalizeFormulaForCompare(expectedExpr)) {
    return {
      matched: true,
      feedback: 'Exact match with the planned solution.',
      userOutput: expectedOp.expectedOutput || expectedExpr,
    };
  }

  if (trimmed.startsWith('=') && expectedOp.formula) {
    const sheet = workbook.sheets.find((s) => s.name === expectedOp.sheetName);
    if (sheet) {
      const headers = (sheet.rows[0] || []).map((c) => String(c ?? ''));
      const dataRows = sheet.rows.slice(1);
      const userEval = evaluateSingleFormulaWithContext(trimmed, headers, dataRows, {
        row: expectedOp.row,
        col: expectedOp.col,
      });
      const expectedEval = evaluateSingleFormulaWithContext(expectedOp.formula, headers, dataRows, {
        row: expectedOp.row,
        col: expectedOp.col,
      });

      if (
        userEval.status === 'verified-engine' &&
        expectedEval.status === 'verified-engine' &&
        userEval.computedValue === expectedEval.computedValue
      ) {
        return {
          matched: true,
          feedback: `Equivalent formula! Both evaluate to ${String(userEval.computedValue)}.`,
          userOutput: String(userEval.computedValue),
        };
      }

      if (userEval.status === 'error') {
        return {
          matched: false,
          feedback: `Formula error: ${userEval.error || String(userEval.computedValue)}`,
          userOutput: String(userEval.computedValue),
        };
      }

      return {
        matched: false,
        feedback: `Your formula evaluated to ${String(userEval.computedValue)}, while the target formula is ${expectedOp.formula}.`,
        userOutput: String(userEval.computedValue),
      };
    }
  }

  return {
    matched: false,
    feedback: `Not quite. Hint: ${expectedOp.formulaReason || expectedOp.simpleExplanation}`,
  };
}

const STEP_SESSIONS_STORAGE_KEY = 'sheetcraft_step_sessions_v1';

export function loadSavedStepSessions(): StepExecutionSessionRecord[] {
  try {
    if (typeof localStorage === 'undefined') return [];
    const raw = localStorage.getItem(STEP_SESSIONS_STORAGE_KEY);
    return raw ? (JSON.parse(raw) as StepExecutionSessionRecord[]) : [];
  } catch {
    return [];
  }
}

export function saveStepSessionRecord(session: StepExecutionSessionRecord): StepExecutionSessionRecord[] {
  const existing = loadSavedStepSessions();
  const next = [session, ...existing.filter((s) => s.id !== session.id)].slice(0, 25);
  try {
    if (typeof localStorage !== 'undefined') {
      localStorage.setItem(STEP_SESSIONS_STORAGE_KEY, JSON.stringify(next));
    }
  } catch {
    // Ignore storage quota errors
  }
  return next;
}

export function deleteStepSessionRecord(sessionId: string): StepExecutionSessionRecord[] {
  const next = loadSavedStepSessions().filter((s) => s.id !== sessionId);
  try {
    if (typeof localStorage !== 'undefined') {
      localStorage.setItem(STEP_SESSIONS_STORAGE_KEY, JSON.stringify(next));
    }
  } catch {
    // Ignore
  }
  return next;
}

// --- Human-Paced Live Auto-Solver State Machine ---

export const LIVE_SOLVER_SPEED_OPTIONS: Array<{ value: LiveSolverSpeed; label: string }> = [
  { value: 0.5, label: '0.5x Slow' },
  { value: 1, label: '1x Human Speed' },
  { value: 2, label: '2x Fast' },
  { value: 'instant', label: 'Instant' },
];

export interface LiveTimingConfig {
  announceMs: number;
  charMs: number;
  maxTypeMs: number;
  commitMs: number;
}

export const DEFAULT_HUMAN_TIMINGS: LiveTimingConfig = {
  announceMs: 500,
  charMs: 42,
  maxTypeMs: 1650,
  commitMs: 350,
};

export function computeLiveStepTimings(
  speed: LiveSolverSpeed,
  textLength: number,
  base: LiveTimingConfig = DEFAULT_HUMAN_TIMINGS,
): { announceMs: number; perCharMs: number; commitMs: number } {
  if (speed === 'instant') {
    return { announceMs: 0, perCharMs: 0, commitMs: 0 };
  }
  const factor = 1 / speed;
  const announceMs = Math.round(base.announceMs * factor);
  const commitMs = Math.round(base.commitMs * factor);
  const rawTotalType = textLength * base.charMs * factor;
  const cappedTotalType = Math.min(base.maxTypeMs * factor, rawTotalType);
  const perCharMs = textLength > 0 ? Math.max(4, Math.round(cappedTotalType / textLength)) : 0;
  return { announceMs, perCharMs, commitMs };
}

export interface LiveRunnerSnapshot {
  status: 'idle' | 'running' | 'paused' | 'completed' | 'cancelled';
  subPhase: LiveSubPhase;
  currentStepIndex: number;
  activeStep: ExecutionPlanStep | null;
  aiActiveCell: string | null;
  aiPrecedentCells: string[];
  aiAnswerCell: string | null;
  aiTypingText: string | null;
  workbook: WorkbookModel;
  records: ExecutedCellRecord[];
  logs: ExecutionLogEntry[];
  elapsedMs: number;
}

export interface HumanPacedRunnerOptions {
  plan: ExecutionPlan;
  speed?: LiveSolverSpeed;
  ownerId?: string;
  workspaceId?: string;
  sheetName?: string;
  baseTimings?: LiveTimingConfig;
  onUpdate: (snapshot: LiveRunnerSnapshot) => void;
}

export class HumanPacedStepRunner {
  private plan: ExecutionPlan;
  private sheetName: string;
  private speed: LiveSolverSpeed;
  private baseTimings: LiveTimingConfig;
  private onUpdate: (snapshot: LiveRunnerSnapshot) => void;

  private status: LiveRunnerSnapshot['status'] = 'idle';
  private subPhase: LiveSubPhase = 'idle';
  private currentStepIndex = 0;
  private aiActiveCell: string | null = null;
  private aiPrecedentCells: string[] = [];
  private aiAnswerCell: string | null = null;
  private aiTypingText: string | null = null;
  private workbook: WorkbookModel;
  private records: ExecutedCellRecord[];
  private logs: ExecutionLogEntry[] = [];
  private elapsedMs = 0;

  private ownerId: string;
  private workspaceId: string;
  private timers = new Set<ReturnType<typeof setTimeout>>();
  private waitResolvers = new Set<(ok: boolean) => void>();
  private destroyed = false;
  private runToken = 0;

  constructor(options: HumanPacedRunnerOptions) {
    if (!options.plan || !Array.isArray(options.plan.steps) || options.plan.steps.length === 0) {
      throw new Error('Execution plan must include at least one atomic step.');
    }
    this.plan = options.plan;
    this.speed = options.speed ?? 1;
    this.ownerId = options.ownerId ?? 'local_user';
    this.workspaceId = options.workspaceId ?? 'ws_personal';
    this.sheetName = options.sheetName ?? 'LiveSolver';
    this.baseTimings = options.baseTimings ?? DEFAULT_HUMAN_TIMINGS;
    this.onUpdate = options.onUpdate;

    this.workbook = createLiveSandboxWorkbook(this.plan, this.ownerId, this.workspaceId, this.sheetName);
    this.records = this.buildInitialRecords();
  }

  private buildInitialRecords(): ExecutedCellRecord[] {
    return this.plan.steps.map((step) => ({
      ...liveStepToPlannedOperation(step, this.sheetName),
      previousValue: null,
      actualOutput: null,
      verificationStatus: step.operation === 'set_formula' ? 'syntax-checked' : 'data-entered',
      status: 'pending',
    }));
  }

  public getSnapshot(): LiveRunnerSnapshot {
    const activeStep =
      this.currentStepIndex < this.plan.steps.length ? this.plan.steps[this.currentStepIndex] : null;
    return {
      status: this.status,
      subPhase: this.subPhase,
      currentStepIndex: this.currentStepIndex,
      activeStep,
      aiActiveCell: this.aiActiveCell,
      aiPrecedentCells: [...this.aiPrecedentCells],
      aiAnswerCell: this.aiAnswerCell,
      aiTypingText: this.aiTypingText,
      workbook: this.workbook,
      records: [...this.records],
      logs: [...this.logs],
      elapsedMs: this.elapsedMs,
    };
  }

  private emit(): void {
    if (!this.destroyed) {
      this.onUpdate(this.getSnapshot());
    }
  }

  private clearTimers(): void {
    for (const t of this.timers) {
      clearTimeout(t);
    }
    this.timers.clear();
    for (const resolve of this.waitResolvers) {
      resolve(false);
    }
    this.waitResolvers.clear();
  }

  private wait(ms: number, token: number): Promise<boolean> {
    if (ms <= 0) {
      return Promise.resolve(!this.destroyed && token === this.runToken && this.status === 'running');
    }
    return new Promise((resolve) => {
      const done = (ok: boolean) => {
        this.waitResolvers.delete(done);
        resolve(ok);
      };
      this.waitResolvers.add(done);
      const timer = setTimeout(() => {
        this.timers.delete(timer);
        done(!this.destroyed && token === this.runToken && this.status === 'running');
      }, ms);
      this.timers.add(timer);
    });
  }

  public setSpeed(nextSpeed: LiveSolverSpeed): void {
    this.speed = nextSpeed;
  }

  public getSpeed(): LiveSolverSpeed {
    return this.speed;
  }

  public async play(): Promise<void> {
    if (this.destroyed || this.status === 'running' || this.plan.steps.length === 0) return;
    if (this.currentStepIndex >= this.plan.steps.length) {
      this.restart();
    }
    this.status = 'running';
    this.runToken += 1;
    const token = this.runToken;
    this.emit();
    await this.runLoop(token);
  }

  public pause(): void {
    if (this.destroyed || this.status !== 'running') return;
    this.runToken += 1;
    this.clearTimers();
    this.status = 'paused';
    this.subPhase = 'paused';
    this.aiTypingText = null;
    this.emit();
  }

  public async resume(): Promise<void> {
    if (this.destroyed || this.status !== 'paused' || this.plan.steps.length === 0) return;
    await this.play();
  }

  public stepForward(): void {
    if (this.destroyed || this.plan.steps.length === 0) return;
    if (this.status === 'running') {
      this.pause();
    }
    if (this.currentStepIndex >= this.plan.steps.length) return;

    const step = this.plan.steps[this.currentStepIndex];
    this.aiActiveCell = step.cell;
    this.aiPrecedentCells = [...step.precedentCells];
    this.aiTypingText = null;
    this.commitSingleStep(this.currentStepIndex);

    if (this.currentStepIndex >= this.plan.steps.length) {
      this.finishAll();
    } else {
      this.status = 'paused';
      this.subPhase = 'paused';
      this.emit();
    }
  }

  public restart(): void {
    if (this.destroyed) return;
    this.runToken += 1;
    this.clearTimers();
    this.status = 'idle';
    this.subPhase = 'idle';
    this.currentStepIndex = 0;
    this.aiActiveCell = null;
    this.aiPrecedentCells = [];
    this.aiAnswerCell = null;
    this.aiTypingText = null;
    this.elapsedMs = 0;
    this.workbook = createLiveSandboxWorkbook(this.plan, this.ownerId, this.workspaceId, this.sheetName);
    this.records = this.buildInitialRecords();
    this.logs = [];
    this.emit();
  }

  public destroy(): void {
    this.destroyed = true;
    this.runToken += 1;
    this.status = 'cancelled';
    this.clearTimers();
  }

  private commitSingleStep(idx: number): void {
    const step = this.plan.steps[idx];
    const plannedOp = this.records[idx];
    const startedAt = Date.now();
    const res = executeCellOperation(this.workbook, plannedOp);
    this.workbook = res.nextWorkbook;
    this.records[idx] = res.record;
    this.elapsedMs += Math.max(res.record.durationMs || 1, Date.now() - startedAt);

    if (step.operation === 'highlight_answer' || step.cell === this.plan.finalAnswerCell) {
      if (step.operation === 'highlight_answer' || idx === this.plan.steps.length - 1) {
        this.aiAnswerCell = this.plan.finalAnswerCell;
      }
    }

    this.logs = [
      {
        ...res.log,
        message: `Step ${step.stepNumber} [${step.cell}]: ${step.title} — ${step.explanation}`,
      },
      ...this.logs.slice(0, 199),
    ];
    this.currentStepIndex = idx + 1;
  }

  private finishAll(): void {
    this.status = 'completed';
    this.subPhase = 'completed';
    this.aiActiveCell = null;
    this.aiPrecedentCells = [];
    this.aiTypingText = null;
    this.aiAnswerCell = this.plan.finalAnswerCell;
    this.emit();
  }

  private async runLoop(token: number): Promise<void> {
    while (!this.destroyed && token === this.runToken && this.status === 'running') {
      const idx = this.currentStepIndex;
      if (idx >= this.plan.steps.length) {
        this.finishAll();
        return;
      }

      const step = this.plan.steps[idx];
      const valueText =
        step.operation === 'set_header' ||
        step.operation === 'set_value' ||
        step.operation === 'set_formula'
          ? String(step.value ?? '')
          : '';
      const timings = computeLiveStepTimings(this.speed, valueText.length, this.baseTimings);

      // Phase 1: Announce & Focus
      this.subPhase = 'announcing';
      this.aiActiveCell = step.cell;
      this.aiPrecedentCells = [...step.precedentCells];
      this.aiTypingText = null;
      this.emit();

      if (timings.announceMs > 0) {
        const ok = await this.wait(timings.announceMs, token);
        if (!ok) return;
        this.elapsedMs += timings.announceMs;
      }

      // Phase 2: Simulated Character-by-Character Typing
      if (valueText.length > 0 && timings.perCharMs > 0) {
        this.subPhase = 'typing';
        for (let c = 1; c <= valueText.length; c++) {
          if (this.destroyed || token !== this.runToken || this.status !== 'running') return;
          this.aiTypingText = valueText.slice(0, c);
          this.emit();
          const ok = await this.wait(timings.perCharMs, token);
          if (!ok) return;
          this.elapsedMs += timings.perCharMs;
        }
      }

      // Phase 3: Commit, Calculate via HyperFormula & Evaluate Pause
      this.subPhase = 'committing';
      this.aiTypingText = null;
      this.commitSingleStep(idx);
      this.emit();

      if (timings.commitMs > 0 && idx < this.plan.steps.length - 1) {
        const ok = await this.wait(timings.commitMs, token);
        if (!ok) return;
        this.elapsedMs += timings.commitMs;
      }
    }
  }
}
