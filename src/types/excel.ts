export type CellValue = string | number | boolean | null;

export type CellFormatType = 'general' | 'number' | 'currency' | 'percent' | 'date' | 'text';

export interface CellStyle {
  bold?: boolean;
  italic?: boolean;
  align?: 'left' | 'center' | 'right';
  bgColor?: string;
  textColor?: string;
  border?: boolean;
  format?: CellFormatType;
  currencySymbol?: string;
  decimals?: number;
  note?: string;
  dataValidation?: {
    type: 'list' | 'number' | 'textLength';
    criteria: string;
  };
  conditionalRule?: {
    operator: '>' | '<' | '==' | 'contains';
    value: string;
    bgColor: string;
    textColor: string;
  };
}

export interface MergedCellRange {
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

export interface SheetData {
  id: string;
  name: string;
  rows: CellValue[][];
  colWidths: Record<number, number>;
  rowHeights: Record<number, number>;
  cellStyles: Record<string, CellStyle>;
  frozenRows: number;
  frozenCols: number;
  mergedCells?: MergedCellRange[];
  namedRanges?: Record<string, string>;
  protected?: boolean;
  printOrientation?: 'portrait' | 'landscape';
}

export interface WorkbookModel {
  id: string;
  name: string;
  folder: string;
  description?: string;
  workspaceId: string;
  ownerId: string;
  activeSheet: string;
  sheets: SheetData[];
  editorIds: string[];
  viewerIds: string[];
  versionCount: number;
  createdAt: string;
  updatedAt: string;
}

export interface WorkbookVersionSnapshot {
  id: string;
  workbookId: string;
  versionNumber: number;
  summary: string;
  createdBy: string;
  sheets: Array<{
    id: string;
    name: string;
    rows: CellValue[][];
  }>;
  createdAt: string;
}

export type AIProviderId = 'gemini' | 'openai-compatible';

export interface AIUsageMetrics {
  promptTokens: number;
  outputTokens: number;
  totalTokens: number;
  model: string;
  provider: AIProviderId;
  fallbackUsed?: boolean;
}

export interface AISpreadsheetPlan {
  title: string;
  summary: string;
  explanation: string;
  auditNotes: string[];
  sheets: Array<{
    name: string;
    description: string;
    headers: string[];
    rows: CellValue[][];
    formulas: Array<{ cell: string; formula: string; explanation: string }>;
  }>;
  usage?: AIUsageMetrics;
}

export interface AIFormulaLabResult {
  modernFormula: string;
  legacyFormula: string;
  explanation: string;
  inputAssumptions: string[];
  expectedOutput: string;
  compatibility: string;
  dependencies: string[];
  optimizationNotes: string;
  validationStatus: 'verified-engine' | 'syntax-checked' | 'untested';
  computedValue?: CellValue;
  engineError?: string;
  usage?: AIUsageMetrics;
}

export interface QuestionItem {
  id: number;
  category: string;
  difficulty: 'Foundational' | 'Intermediate' | 'Advanced' | 'Master';
  topic: string;
  prompt: string;
  sampleHeaders: string[];
  sampleRows: CellValue[][];
  modernFormula: string;
  legacyFormula: string;
  explanation: string;
}

export interface ExecutionQuestionResult {
  questionId: number;
  category: string;
  topic: string;
  status: 'completed' | 'failed' | 'skipped';
  modernFormula: string;
  legacyFormula: string;
  computedValue: string;
  validationStatus: 'verified-engine' | 'syntax-checked' | 'error';
  durationMs: number;
  errorMessage?: string;
}

export interface ExecutionLogEntry {
  id: string;
  timestamp: string;
  level: 'info' | 'success' | 'warn' | 'error';
  questionId?: number;
  sheetName?: string;
  cellRef?: string;
  message: string;
  formula?: string;
  computedValue?: string;
  durationMs?: number;
}

export interface ExecutionRunRecord {
  id: string;
  ownerId: string;
  workspaceId: string;
  mode: 'sequential-10k' | 'batch-solve' | 'qa-audit';
  status: 'running' | 'paused' | 'completed' | 'stopped';
  totalQuestions: number;
  completedQuestions: number;
  failedQuestions: number;
  currentIndex: number;
  batchSize: number;
  durationMs: number;
  createdAt: string;
  updatedAt: string;
}

export interface QAAuditIssue {
  testId: string;
  sheet: string;
  cellRef: string;
  formula: string;
  expectedResult: string;
  actualResult: string;
  status: 'verified' | 'mismatch' | 'syntax-error' | 'warning' | 'untested';
  errorDescription: string;
  suggestedCorrection: string;
}

export interface AutomationScriptRecord {
  id: string;
  name: string;
  targetPlatform: 'vba' | 'office-scripts' | 'power-query' | 'formula-pipeline';
  description: string;
  scriptCode: string;
  explanation: string;
  securityWarnings: string[];
  reviewChecklist: string[];
  executionRequirements: string;
  isReviewed: boolean;
  createdAt: string;
  updatedAt: string;
}

export type SubscriptionPlanId = 'free' | 'professional' | 'business' | 'enterprise';

export interface WorkspaceRecord {
  id: string;
  name: string;
  type: 'personal' | 'organization';
  ownerId: string;
  plan: SubscriptionPlanId;
  createdAt: string;
  updatedAt: string;
}

export interface WorkspaceMemberRecord {
  uid: string;
  displayName: string;
  role: 'owner' | 'editor' | 'viewer';
  addedBy: string;
  createdAt: string;
  updatedAt: string;
}

export interface WorkspaceInvitationRecord {
  id: string;
  workspaceId: string;
  inviteeEmail: string;
  role: 'editor' | 'viewer';
  status: 'pending' | 'accepted' | 'revoked';
  invitedBy: string;
  createdAt: string;
  updatedAt: string;
}

export interface UserProfileRecord {
  uid: string;
  displayName: string;
  email?: string;
  role: 'user' | 'admin';
  plan: SubscriptionPlanId;
  activeWorkspaceId?: string;
  theme: 'light' | 'dark';
  aiRequestsUsed: number;
  storageBytesUsed: number;
  createdAt: string;
  updatedAt: string;
}

export type AppPageId =
  | 'dashboard'
  | 'live-solver'
  | 'assistant'
  | 'editor'
  | 'formula-lab'
  | 'analytics'
  | 'data-prep'
  | 'automation'
  | 'engine-10k'
  | 'templates'
  | 'academy'
  | 'history'
  | 'workbooks'
  | 'collaboration'
  | 'settings'
  | 'admin';

export interface AppNotification {
  id: string;
  title: string;
  message: string;
  type: 'info' | 'success' | 'warning' | 'error';
  createdAt: string;
  read: boolean;
}

export type StepSpeedPreset = 'very-slow' | 'slow' | 'normal' | 'fast' | 'instant' | 'custom';

export type LearningMode =
  | 'watch-and-learn'
  | 'guided-learning'
  | 'independent-practice'
  | 'exam-solver'
  | 'formula-deep-dive';

export type CellOperationType =
  | 'create-sheet'
  | 'enter-header'
  | 'enter-data'
  | 'enter-formula'
  | 'apply-format'
  | 'verify-cell';

export type CellOperationStatus = 'pending' | 'active' | 'completed' | 'failed';

export type StepVerificationStatus =
  | 'verified-engine'
  | 'syntax-checked'
  | 'native-excel-required'
  | 'data-entered'
  | 'failed';

export interface PlannedCellOperation {
  id: string;
  sequence: number;
  sheetName: string;
  cellRef: string;
  row: number;
  col: number;
  operationType: CellOperationType;
  value: CellValue;
  formula?: string;
  formatStyle?: Partial<CellStyle>;
  simpleExplanation: string;
  technicalExplanation: string;
  formulaReason?: string;
  functionBreakdown?: Array<{ fn: string; role: string }>;
  cellDependencies?: string[];
  commonErrors?: string;
  expectedOutput?: string;
}

export interface ExecutedCellRecord extends PlannedCellOperation {
  previousValue: CellValue;
  actualOutput: CellValue;
  verificationStatus: StepVerificationStatus;
  status: CellOperationStatus;
  errorMessage?: string;
  executedAt?: string;
  durationMs?: number;
  crossCheckNote?: string;
}

export interface QuestionInterpretation {
  taskSummary: string;
  expectedOutcome: string;
  suppliedDataSummary: string;
  requiredFunctions: string[];
  requiredWorksheets: string[];
  targetRanges: string[];
  assumptions: string[];
  missingInformation: string[];
  needsClarification: boolean;
  clarificationQuestions: string[];
  verificationStrategy: string;
}

export interface StepExecutionPlan {
  id: string;
  question: string;
  title: string;
  workbookName: string;
  interpretation: QuestionInterpretation;
  operations: PlannedCellOperation[];
  summaryNotes: string[];
  chartSuggestion?: {
    sheetName: string;
    labelCol: number;
    valueCol: number;
    title: string;
  };
  usage?: AIUsageMetrics;
}

export interface StepExecutionSessionRecord {
  id: string;
  question: string;
  plan: StepExecutionPlan;
  records: ExecutedCellRecord[];
  currentIndex: number;
  status:
    | 'idle'
    | 'planning'
    | 'awaiting-clarification'
    | 'running'
    | 'paused'
    | 'completed'
    | 'stopped'
    | 'error';
  learningMode: LearningMode;
  speedPreset: StepSpeedPreset;
  customDelayMs: number;
  explanationDepth: 'simple' | 'technical';
  startedAt: string;
  updatedAt: string;
  elapsedMs: number;
  workbookId: string;
}

export type ExecutionStepPhase = 'setup' | 'inputs' | 'intermediate_calc' | 'final_formula' | 'summary';

export type ExecutionStepOperation =
  | 'set_header'
  | 'set_value'
  | 'set_formula'
  | 'format_currency'
  | 'format_percent'
  | 'highlight_answer';

export interface ExecutionPlanStep {
  id: string;
  stepNumber: number;
  phase: ExecutionStepPhase;
  title: string;
  explanation: string;
  cell: string;
  operation: ExecutionStepOperation;
  value: string | number | boolean;
  precedentCells: string[];
}

export interface ExecutionPlan {
  title: string;
  summary: string;
  finalAnswerCell: string;
  finalAnswerSummary: string;
  steps: ExecutionPlanStep[];
  usage?: AIUsageMetrics;
}

export type LiveSolverSpeed = 0.5 | 1 | 2 | 'instant';

export type LiveSubPhase =
  | 'idle'
  | 'announcing'
  | 'typing'
  | 'committing'
  | 'paused'
  | 'completed'
  | 'error';

