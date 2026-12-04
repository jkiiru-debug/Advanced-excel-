import type {
  CellFormatType,
  CellOperationType,
  CellStyle,
  CellValue,
  ExecutedCellRecord,
  ExecutionPlan,
  ExecutionPlanStep,
  ExecutionStepOperation,
  ExecutionStepPhase,
  PlannedCellOperation,
  QuestionInterpretation,
  SheetData,
  StepExecutionPlan,
  WorkbookModel,
} from '../types/excel';
import {
  cellCoordsToRef,
  explainFormulaBreakdown,
  extractCellDependencies,
  refToCellCoords,
  validateFormulaSyntax,
} from '../utils/formulaEngine';
import { createEmptySheet } from '../utils/workbook';

export function expandPrecedentRefs(refs: string[]): string[] {
  const expanded = new Set<string>();
  for (const raw of refs) {
    const cleaned = raw.replace(/\$/g, '').trim().toUpperCase();
    const withoutSheet = cleaned.includes('!') ? cleaned.split('!').pop() || cleaned : cleaned;
    if (withoutSheet.includes(':')) {
      const [startRef, endRef] = withoutSheet.split(':');
      const start = refToCellCoords(startRef);
      const end = refToCellCoords(endRef);
      if (start && end) {
        const rMin = Math.min(start.row, end.row);
        const rMax = Math.max(start.row, end.row);
        const cMin = Math.min(start.col, end.col);
        const cMax = Math.max(start.col, end.col);
        let count = 0;
        for (let r = rMin; r <= rMax && count < 60; r++) {
          for (let c = cMin; c <= cMax && count < 60; c++) {
            expanded.add(cellCoordsToRef(r, c));
            count += 1;
          }
        }
        continue;
      }
    }
    const coords = refToCellCoords(withoutSheet);
    if (coords) {
      expanded.add(cellCoordsToRef(coords.row, coords.col));
    }
  }
  return Array.from(expanded);
}

const LIVE_PHASES = new Set<ExecutionStepPhase>([
  'setup',
  'inputs',
  'intermediate_calc',
  'final_formula',
  'summary',
]);

const OPERATION_ALIASES: Record<string, ExecutionStepOperation> = {
  set_header: 'set_header',
  write_text: 'set_header',
  text: 'set_header',
  header: 'set_header',
  'enter-header': 'set_header',
  enter_header: 'set_header',
  label: 'set_header',
  set_label: 'set_header',

  set_value: 'set_value',
  write_value: 'set_value',
  number: 'set_value',
  value: 'set_value',
  input: 'set_value',
  'enter-data': 'set_value',
  enter_data: 'set_value',
  set_number: 'set_value',
  write_number: 'set_value',

  set_formula: 'set_formula',
  formula: 'set_formula',
  write_formula: 'set_formula',
  'enter-formula': 'set_formula',
  enter_formula: 'set_formula',
  calculate: 'set_formula',

  format_currency: 'format_currency',
  currency: 'format_currency',
  format_percent: 'format_percent',
  percent: 'format_percent',
  percentage: 'format_percent',

  highlight_answer: 'highlight_answer',
  highlight: 'highlight_answer',
  answer: 'highlight_answer',
};

export function extractJsonFromLLMText(rawText: string): unknown {
  const trimmed = rawText.trim();
  if (!trimmed) {
    throw new Error('Execution plan response was empty.');
  }

  try {
    return JSON.parse(trimmed);
  } catch {
    // Continue to unwrap markdown fences or prose
  }

  const fenceMatch = trimmed.match(/```(?:json|JSON)?\s*([\s\S]*?)\s*```/);
  if (fenceMatch && fenceMatch[1]) {
    try {
      return JSON.parse(fenceMatch[1].trim());
    } catch {
      // Continue to bracket slice
    }
  }

  const firstObj = trimmed.indexOf('{');
  const firstArr = trimmed.indexOf('[');
  let start = -1;
  let end = -1;
  if (firstObj !== -1 && (firstArr === -1 || firstObj < firstArr)) {
    start = firstObj;
    end = trimmed.lastIndexOf('}');
  } else if (firstArr !== -1) {
    start = firstArr;
    end = trimmed.lastIndexOf(']');
  }

  if (start !== -1 && end > start) {
    try {
      return JSON.parse(trimmed.slice(start, end + 1));
    } catch {
      // Fall through to diagnostic error
    }
  }

  throw new Error(
    `Execution plan response could not be parsed as valid JSON. Preview: ${trimmed.slice(0, 200)}`,
  );
}

function normalizeCellRefCandidate(rawCell: unknown): { row: number; col: number } | null {
  if (typeof rawCell !== 'string' && typeof rawCell !== 'number') return null;
  let cleaned = String(rawCell).trim().toUpperCase();
  if (!cleaned) return null;
  if (cleaned.includes('!')) {
    cleaned = cleaned.split('!').pop() || cleaned;
  }
  cleaned = cleaned.replace(/\$/g, '').trim();
  if (cleaned.includes(':')) {
    cleaned = cleaned.split(':')[0].trim();
  }
  return refToCellCoords(cleaned);
}

function normalizeLiveOperation(
  rawOp: unknown,
  rawValue: unknown,
): ExecutionStepOperation {
  const key = String(rawOp ?? '')
    .trim()
    .toLowerCase();
  if (key && OPERATION_ALIASES[key]) {
    return OPERATION_ALIASES[key];
  }
  if (typeof rawValue === 'string' && rawValue.trim().startsWith('=')) {
    return 'set_formula';
  }
  if (typeof rawValue === 'number') {
    return 'set_value';
  }
  return 'set_value';
}

function defaultPhaseForOp(op: ExecutionStepOperation): ExecutionStepPhase {
  if (op === 'set_header') return 'setup';
  if (op === 'set_formula') return 'intermediate_calc';
  if (op === 'highlight_answer') return 'summary';
  return 'inputs';
}

export function validateAndNormalizeLiveExecutionPlan(raw: unknown): ExecutionPlan {
  let parsed: unknown = raw;
  if (typeof raw === 'string') {
    try {
      parsed = extractJsonFromLLMText(raw);
    } catch (err) {
      console.warn('[ExecutionPlanner] Unparseable raw execution plan string:', raw.slice(0, 500));
      throw err;
    }
  }

  if (!parsed || typeof parsed !== 'object') {
    console.warn('[ExecutionPlanner] Empty or non-object execution plan payload:', parsed);
    throw new Error('Execution plan response is empty or invalid.');
  }

  // Unwrap nested containers or top-level arrays
  let obj: Record<string, unknown> = Array.isArray(parsed)
    ? { steps: parsed }
    : (parsed as Record<string, unknown>);
  const outerObj = obj;

  const findRawSteps = (container: Record<string, unknown>): unknown[] | null => {
    const candidate =
      container.steps ??
      container.candidateSteps ??
      container.actions ??
      container.operations ??
      (Array.isArray(container.plan) ? container.plan : null);
    if (Array.isArray(candidate)) return candidate;
    return null;
  };

  let rawSteps = findRawSteps(obj);
  if (!rawSteps) {
    const nestedCandidates = [obj.plan, obj.data, obj.result, obj.executionPlan, obj.output];
    for (const nested of nestedCandidates) {
      if (nested && typeof nested === 'object') {
        const nestedObj = Array.isArray(nested)
          ? { steps: nested }
          : (nested as Record<string, unknown>);
        const found = findRawSteps(nestedObj);
        if (found) {
          obj = {
            ...outerObj,
            ...nestedObj,
          };
          rawSteps = found;
          break;
        }
      }
    }
  }

  if (!rawSteps || rawSteps.length === 0) {
    const keys = Object.keys(obj);
    console.warn(
      '[ExecutionPlanner] AI payload contained 0 candidate steps. Keys found:',
      keys,
      'Payload preview:',
      JSON.stringify(obj).slice(0, 500),
    );
    if (keys.length === 0) {
      throw new Error(
        'Received an empty JSON payload ({}) instead of an execution plan. Please retry plan generation.',
      );
    }
    throw new Error(
      'Execution plan must include at least one atomic step. The model returned 0 candidate steps.',
    );
  }

  const normalizedSteps: ExecutionPlanStep[] = [];
  const rejectionReasons: string[] = [];

  for (let idx = 0; idx < rawSteps.length; idx++) {
    const rawStep = rawSteps[idx];
    if (!rawStep || typeof rawStep !== 'object') {
      rejectionReasons.push(`Step ${idx + 1} is not an object`);
      continue;
    }

    const s = rawStep as Record<string, unknown>;
    const rawCellCandidate = s.cell ?? s.targetCell ?? s.cellRef ?? s.ref;
    const coords = normalizeCellRefCandidate(rawCellCandidate);
    if (!coords) {
      rejectionReasons.push(
        `Step ${idx + 1} has invalid cell coordinate "${String(rawCellCandidate ?? '')}"`,
      );
      continue;
    }
    const cell = cellCoordsToRef(coords.row, coords.col);

    const rawValueInput =
      s.formula !== undefined && s.formula !== null && String(s.formula).trim() !== ''
        ? s.formula
        : s.value;

    let operation = normalizeLiveOperation(
      s.operation ?? s.operationType ?? s.type ?? s.action,
      rawValueInput,
    );
    const rawPhase = String(s.phase || '').trim().toLowerCase() as ExecutionStepPhase;
    const phase: ExecutionStepPhase = LIVE_PHASES.has(rawPhase)
      ? rawPhase
      : defaultPhaseForOp(operation);

    let value: string | number | boolean =
      typeof rawValueInput === 'number' || typeof rawValueInput === 'boolean'
        ? rawValueInput
        : String(rawValueInput ?? '');

    // Promote explicit formula strings when operation wasn't formatting/highlight
    if (
      typeof value === 'string' &&
      value.trim().startsWith('=') &&
      operation !== 'format_currency' &&
      operation !== 'format_percent' &&
      operation !== 'highlight_answer'
    ) {
      operation = 'set_formula';
    }

    if (operation === 'set_formula') {
      const fStr = String(value).trim();
      if (!fStr) {
        rejectionReasons.push(`Step ${idx + 1} (${cell}) has an empty formula`);
        continue;
      }
      const formula = fStr.startsWith('=') ? fStr : `=${fStr}`;
      const syntax = validateFormulaSyntax(formula);
      if (!syntax.valid) {
        rejectionReasons.push(
          `Step ${idx + 1} (${cell}) has invalid formula syntax (${syntax.error}): ${formula}`,
        );
        continue;
      }
      value = formula;
    } else if (operation === 'set_value' && typeof value === 'string') {
      const cleanedNum = value.trim().replace(/,/g, '');
      if (/^-?\d+(\.\d+)?$/.test(cleanedNum)) {
        const n = Number(cleanedNum);
        if (!Number.isNaN(n)) value = n;
      }
    }

    const explicitPrecedents = Array.isArray(s.precedentCells)
      ? s.precedentCells.map((p) => String(p))
      : Array.isArray(s.dependencies)
        ? s.dependencies.map((p) => String(p))
        : [];
    const formulaDeps =
      operation === 'set_formula' && typeof value === 'string' ? extractCellDependencies(value) : [];
    const precedentCells = expandPrecedentRefs([...explicitPrecedents, ...formulaDeps]);

    const stepNumber = normalizedSteps.length + 1;
    normalizedSteps.push({
      id: String(s.id || `live_step_${stepNumber}`),
      stepNumber,
      phase,
      title: String(s.title || `${operation.replace(/_/g, ' ')} at ${cell}`),
      explanation: String(
        s.explanation ||
          s.reason ||
          s.description ||
          `Populate cell ${cell} as part of the solution workflow.`,
      ),
      cell,
      operation,
      value,
      precedentCells,
    });
  }

  if (normalizedSteps.length === 0) {
    console.warn('[ExecutionPlanner] All returned steps failed validation:', {
      rawStepCount: rawSteps.length,
      rejectionReasons,
      payloadPreview: JSON.stringify(obj).slice(0, 500),
    });
    const firstSyntaxErr = rejectionReasons.find((r) => /invalid formula syntax|invalid cell coordinate/i.test(r));
    if (rejectionReasons.length === 1 && firstSyntaxErr) {
      throw new Error(firstSyntaxErr);
    }
    throw new Error(
      `Execution plan must include at least one atomic step. All ${rawSteps.length} returned steps failed validation: ${rejectionReasons.slice(0, 3).join('; ')}`,
    );
  }

  const answerCoords = normalizeCellRefCandidate(obj.finalAnswerCell ?? obj.answerCell ?? obj.targetCell);
  const finalAnswerCell = answerCoords
    ? cellCoordsToRef(answerCoords.row, answerCoords.col)
    : normalizedSteps[normalizedSteps.length - 1].cell;

  return {
    title: String(obj.title || 'Live Auto-Solver Solution'),
    summary: String(obj.summary || 'Autonomous step-by-step spreadsheet solution.'),
    finalAnswerCell,
    finalAnswerSummary: String(obj.finalAnswerSummary || 'Final answer computed and verified.'),
    steps: normalizedSteps,
    usage: obj.usage as ExecutionPlan['usage'],
  };
}

export function liveStepToPlannedOperation(
  step: ExecutionPlanStep,
  sheetName = 'LiveSolver',
): PlannedCellOperation {
  const coords = refToCellCoords(step.cell) || { row: 0, col: 0 };
  const isFormula = step.operation === 'set_formula';
  const formulaStr = isFormula ? String(step.value) : undefined;
  const breakdown = formulaStr ? explainFormulaBreakdown(formulaStr) : null;

  let operationType: CellOperationType = 'enter-data';
  let formatStyle: Partial<CellStyle> | undefined;

  if (step.operation === 'set_header') {
    operationType = 'enter-header';
    formatStyle = { bold: true };
  } else if (step.operation === 'set_formula') {
    operationType = 'enter-formula';
    formatStyle = { align: 'right' };
  } else if (step.operation === 'format_currency') {
    operationType = 'apply-format';
    formatStyle = { format: 'currency', currencySymbol: '$', align: 'right' };
  } else if (step.operation === 'format_percent') {
    operationType = 'apply-format';
    formatStyle = { format: 'percent', align: 'right' };
  } else if (step.operation === 'highlight_answer') {
    operationType = 'apply-format';
    formatStyle = { bold: true };
  } else if (typeof step.value === 'number') {
    formatStyle = { align: 'right' };
  }

  return {
    id: step.id,
    sequence: step.stepNumber,
    sheetName,
    cellRef: step.cell,
    row: coords.row,
    col: coords.col,
    operationType,
    value: step.value,
    formula: formulaStr,
    formatStyle,
    simpleExplanation: step.explanation,
    technicalExplanation: `[${step.phase.replace('_', ' ')}] ${step.title} at ${sheetName}!${step.cell}${formulaStr ? ` using ${formulaStr}` : ''}.`,
    formulaReason: step.explanation,
    functionBreakdown: breakdown?.functions,
    cellDependencies: step.precedentCells.length > 0 ? step.precedentCells : breakdown?.dependencies,
    commonErrors: breakdown?.commonPitfalls,
    expectedOutput: step.operation === 'highlight_answer' ? 'Highlighted Final Answer' : undefined,
  };
}

export function livePlanToStepExecutionPlan(
  plan: ExecutionPlan,
  question: string,
  sheetName = 'LiveSolver',
): StepExecutionPlan {
  const operations = plan.steps.map((s) => liveStepToPlannedOperation(s, sheetName));
  const usedFns = Array.from(
    new Set(operations.flatMap((o) => (o.functionBreakdown || []).map((f) => f.fn))),
  );
  return {
    id: `live_plan_${Date.now()}`,
    question,
    title: plan.title,
    workbookName: plan.title,
    interpretation: {
      taskSummary: plan.summary,
      expectedOutcome: plan.finalAnswerSummary,
      suppliedDataSummary: 'Parsed directly from Live Auto-Solver question input.',
      requiredFunctions: usedFns,
      requiredWorksheets: [sheetName],
      targetRanges: [plan.finalAnswerCell],
      assumptions: [],
      missingInformation: [],
      needsClarification: false,
      clarificationQuestions: [],
      verificationStrategy: 'Every formula evaluated live via HyperFormula.',
    },
    operations,
    summaryNotes: [plan.finalAnswerSummary],
    usage: plan.usage,
  };
}

export function createLiveSandboxWorkbook(
  plan?: ExecutionPlan | null,
  ownerId = 'local_user',
  workspaceId = 'ws_personal',
  sheetName = 'LiveSolver',
): WorkbookModel {
  let maxRow = 22;
  let maxCol = 8;
  if (plan) {
    for (const s of plan.steps) {
      const c = refToCellCoords(s.cell);
      if (c) {
        maxRow = Math.max(maxRow, c.row + 5);
        maxCol = Math.max(maxCol, c.col + 3);
      }
    }
  }
  const sheet = createEmptySheet(sheetName, maxRow, maxCol);
  const now = new Date().toISOString();
  return {
    id: `wb_live_sandbox_${Date.now()}`,
    name: plan?.title || 'Live Auto-Solver Sandbox',
    folder: 'Live Auto-Solver',
    description: plan?.summary || 'Isolated live execution sandbox',
    workspaceId,
    ownerId,
    activeSheet: sheetName,
    sheets: [sheet],
    editorIds: [],
    viewerIds: [],
    versionCount: 1,
    createdAt: now,
    updatedAt: now,
  };
}

export interface RawStepPlanPayload {
  title?: string;
  workbookName?: string;
  interpretation?: Partial<QuestionInterpretation>;
  operations?: Array<{
    sheetName?: string;
    cellRef?: string;
    operationType?: string;
    valueType?: string;
    value?: unknown;
    numberFormat?: string;
    bold?: boolean;
    simpleExplanation?: string;
    technicalExplanation?: string;
    formulaReason?: string;
    commonErrors?: string;
    expectedOutput?: string;
  }>;
  summaryNotes?: string[];
  chartSuggestion?: {
    sheetName: string;
    labelCol: number;
    valueCol: number;
    title: string;
  };
  usage?: StepExecutionPlan['usage'];
}

export function sanitizeSheetTitle(name: string | undefined, fallback = 'Sheet1'): string {
  const cleaned = (name || fallback).replace(/[\\/?*[\]:]/g, '_').trim().slice(0, 31);
  return cleaned || fallback;
}

function parseOperationType(raw: string | undefined, value: CellValue): CellOperationType {
  if (
    raw === 'create-sheet' ||
    raw === 'enter-header' ||
    raw === 'enter-data' ||
    raw === 'enter-formula' ||
    raw === 'apply-format' ||
    raw === 'verify-cell'
  ) {
    return raw;
  }
  if (typeof value === 'string' && value.startsWith('=')) return 'enter-formula';
  return 'enter-data';
}

function parseNumberFormat(raw: string | undefined): CellFormatType {
  if (raw === 'number' || raw === 'currency' || raw === 'percent' || raw === 'date' || raw === 'text') {
    return raw;
  }
  return 'general';
}

function coerceCellValue(rawVal: unknown, valueType?: string): CellValue {
  if (rawVal === null || rawVal === undefined) return null;
  if (typeof rawVal === 'number' || typeof rawVal === 'boolean') return rawVal;
  const str = String(rawVal).trim();
  if (str === '') return null;
  if (valueType === 'formula' || str.startsWith('=')) {
    return str.startsWith('=') ? str : `=${str}`;
  }
  if (valueType === 'boolean') {
    return str.toUpperCase() === 'TRUE';
  }
  if (valueType === 'number' || /^-?\d+(\.\d+)?$/.test(str)) {
    const cleanedNum = str.replace(/,/g, '');
    const parsed = Number(cleanedNum);
    if (!Number.isNaN(parsed) && cleanedNum !== '') return parsed;
  }
  return String(rawVal);
}

export function normalizeExecutionPlan(raw: RawStepPlanPayload, question: string): StepExecutionPlan {
  const id = `plan_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
  const rawInterp = raw.interpretation || {};

  const requiredWorksheets = Array.isArray(rawInterp.requiredWorksheets) && rawInterp.requiredWorksheets.length > 0
    ? rawInterp.requiredWorksheets.map((s) => sanitizeSheetTitle(s))
    : ['Analysis'];

  const interpretation: QuestionInterpretation = {
    taskSummary: rawInterp.taskSummary || 'Solve the requested Excel task step by step.',
    expectedOutcome: rawInterp.expectedOutcome || 'Constructed workbook with verified formulas and calculated totals.',
    suppliedDataSummary: rawInterp.suppliedDataSummary || 'Parsed directly from the submitted question.',
    requiredFunctions: Array.isArray(rawInterp.requiredFunctions) ? rawInterp.requiredFunctions : [],
    requiredWorksheets: Array.from(new Set(requiredWorksheets)),
    targetRanges: Array.isArray(rawInterp.targetRanges) ? rawInterp.targetRanges : [],
    assumptions: Array.isArray(rawInterp.assumptions) ? rawInterp.assumptions : [],
    missingInformation: Array.isArray(rawInterp.missingInformation) ? rawInterp.missingInformation : [],
    needsClarification: Boolean(rawInterp.needsClarification),
    clarificationQuestions: Array.isArray(rawInterp.clarificationQuestions) ? rawInterp.clarificationQuestions : [],
    verificationStrategy:
      rawInterp.verificationStrategy ||
      'Evaluate every formula with HyperFormula and cross-check summary totals independently.',
  };

  const rawOps = Array.isArray(raw.operations) ? raw.operations : [];
  const operations: PlannedCellOperation[] = [];
  const sheetsCreated = new Set<string>();

  for (const op of rawOps) {
    const sheetName = sanitizeSheetTitle(op.sheetName, interpretation.requiredWorksheets[0] || 'Analysis');
    const coerced = coerceCellValue(op.value, op.valueType);
    let opType = parseOperationType(op.operationType, coerced);

    const coords = refToCellCoords(op.cellRef || 'A1') || { row: 0, col: 0 };
    const canonicalRef = cellCoordsToRef(coords.row, coords.col);

    if (opType !== 'create-sheet' && !sheetsCreated.has(sheetName)) {
      sheetsCreated.add(sheetName);
      operations.push({
        id: `op_${operations.length + 1}`,
        sequence: operations.length + 1,
        sheetName,
        cellRef: 'A1',
        row: 0,
        col: 0,
        operationType: 'create-sheet',
        value: sheetName,
        simpleExplanation: `Create and activate the "${sheetName}" worksheet.`,
        technicalExplanation: `Initialize worksheet "${sheetName}" with frozen header row and formatted grid structure.`,
        expectedOutput: `Worksheet "${sheetName}" active`,
      });
    }

    if (opType === 'create-sheet') {
      if (sheetsCreated.has(sheetName)) continue;
      sheetsCreated.add(sheetName);
    }

    const isFormula = typeof coerced === 'string' && coerced.startsWith('=');
    if (isFormula && opType !== 'enter-formula') {
      opType = 'enter-formula';
    }

    const fmt = parseNumberFormat(op.numberFormat);
    const formatStyle: Partial<CellStyle> = {};
    if (fmt !== 'general') formatStyle.format = fmt;
    if (fmt === 'currency') formatStyle.currencySymbol = '$';
    if (op.bold || opType === 'enter-header') formatStyle.bold = true;
    if (typeof coerced === 'number' || fmt === 'currency' || fmt === 'percent' || fmt === 'number') {
      formatStyle.align = 'right';
    }

    const breakdown = isFormula ? explainFormulaBreakdown(String(coerced)) : null;

    operations.push({
      id: `op_${operations.length + 1}`,
      sequence: operations.length + 1,
      sheetName,
      cellRef: canonicalRef,
      row: coords.row,
      col: coords.col,
      operationType: opType,
      value: coerced,
      formula: isFormula ? String(coerced) : undefined,
      formatStyle: Object.keys(formatStyle).length > 0 ? formatStyle : undefined,
      simpleExplanation:
        op.simpleExplanation ||
        (isFormula
          ? `Enter formula ${coerced} into ${canonicalRef} to calculate ${op.expectedOutput || 'the result'}.`
          : `Enter "${String(coerced ?? '')}" into cell ${canonicalRef}.`),
      technicalExplanation:
        op.technicalExplanation ||
        op.simpleExplanation ||
        `Write ${isFormula ? `formula ${coerced}` : `value ${String(coerced ?? '')}`} at ${sheetName}!${canonicalRef}.`,
      formulaReason: op.formulaReason || undefined,
      functionBreakdown: breakdown?.functions,
      cellDependencies: breakdown?.dependencies,
      commonErrors: op.commonErrors || breakdown?.commonPitfalls,
      expectedOutput: op.expectedOutput || undefined,
    });
  }

  return {
    id,
    question,
    title: raw.title || 'Autonomous Step-by-Step Solution',
    workbookName: raw.workbookName || 'Step-by-Step Solution',
    interpretation,
    operations,
    summaryNotes: Array.isArray(raw.summaryNotes) ? raw.summaryNotes : [],
    chartSuggestion: raw.chartSuggestion
      ? {
          ...raw.chartSuggestion,
          sheetName: sanitizeSheetTitle(raw.chartSuggestion.sheetName, interpretation.requiredWorksheets[0] || 'Analysis'),
        }
      : undefined,
    usage: raw.usage,
  };
}

export function createInitialExecutionRecords(plan: StepExecutionPlan): ExecutedCellRecord[] {
  return plan.operations.map((op) => ({
    ...op,
    previousValue: null,
    actualOutput: null,
    verificationStatus: op.operationType === 'enter-formula' ? 'syntax-checked' : 'data-entered',
    status: 'pending',
  }));
}

export function createBlankStepWorkbook(
  plan: StepExecutionPlan,
  ownerId = 'local_user',
  workspaceId = 'ws_personal',
): WorkbookModel {
  const firstSheetName =
    plan.operations.find((o) => o.sheetName)?.sheetName ||
    plan.interpretation.requiredWorksheets[0] ||
    'Analysis';

  const maxRow = plan.operations.reduce((m, o) => Math.max(m, o.row + 4), 20);
  const maxCol = plan.operations.reduce((m, o) => Math.max(m, o.col + 3), 10);
  const sheet: SheetData = createEmptySheet(firstSheetName, maxRow, maxCol);
  const now = new Date().toISOString();

  return {
    id: `wb_step_${Date.now()}`,
    name: plan.workbookName || plan.title || 'Step-by-Step Workbook',
    folder: 'Step-by-Step Tutor',
    description: plan.interpretation.taskSummary,
    workspaceId,
    ownerId,
    activeSheet: sheet.name,
    sheets: [sheet],
    editorIds: [],
    viewerIds: [],
    versionCount: 1,
    createdAt: now,
    updatedAt: now,
  };
}

export function getNextRowEndIndex(operations: PlannedCellOperation[], fromIndex: number): number {
  if (fromIndex < 0 || fromIndex >= operations.length) return fromIndex;
  const firstOp = operations[fromIndex];
  // If starting on a sheet creation op, advance through the first populated row on that sheet
  let anchorIndex = fromIndex;
  if (firstOp.operationType === 'create-sheet' && fromIndex + 1 < operations.length) {
    anchorIndex = fromIndex + 1;
  }
  const anchor = operations[anchorIndex];
  let end = anchorIndex;
  while (
    end + 1 < operations.length &&
    operations[end + 1].sheetName === anchor.sheetName &&
    operations[end + 1].row === anchor.row
  ) {
    end += 1;
  }
  return end;
}

export function getNextSheetEndIndex(operations: PlannedCellOperation[], fromIndex: number): number {
  if (fromIndex < 0 || fromIndex >= operations.length) return fromIndex;
  const targetSheet = operations[fromIndex].sheetName;
  let end = fromIndex;
  while (end + 1 < operations.length && operations[end + 1].sheetName === targetSheet) {
    end += 1;
  }
  return end;
}
