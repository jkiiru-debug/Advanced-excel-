import type { AIProviderId, ExecutionPlan, StepExecutionPlan, WorkbookModel } from '../types/excel';
import { apiRequest } from '../utils/apiClient';
import {
  normalizeExecutionPlan,
  validateAndNormalizeLiveExecutionPlan,
  type RawStepPlanPayload,
} from './ExecutionPlanner';

export interface InterpretQuestionParams {
  question: string;
  clarificationAnswer?: string;
  activeWorkbook?: WorkbookModel;
  includeActiveContext?: boolean;
  provider: AIProviderId;
  model: string;
}

export async function interpretAndPlanQuestion(params: InterpretQuestionParams): Promise<StepExecutionPlan> {
  const { question, clarificationAnswer, activeWorkbook, includeActiveContext, provider, model } = params;

  const workbookContext =
    includeActiveContext && activeWorkbook
      ? `Workbook: ${activeWorkbook.name}\nSheets: ${activeWorkbook.sheets
          .map((s) => `${s.name} (Headers: ${JSON.stringify(s.rows[0] || [])})`)
          .join('; ')}`
      : undefined;

  const raw = await apiRequest<RawStepPlanPayload>('/api/ai/step-execution-plan', {
    method: 'POST',
    body: {
      question,
      clarificationAnswer,
      workbookContext,
      provider,
      model,
    },
  });

  return normalizeExecutionPlan(raw, question);
}

export interface GenerateLivePlanParams {
  question: string;
  provider: AIProviderId;
  model: string;
}

export async function generateLiveExecutionPlan(params: GenerateLivePlanParams): Promise<ExecutionPlan> {
  const raw = await apiRequest<unknown>('/api/ai/generate-execution-plan', {
    method: 'POST',
    body: {
      question: params.question,
      provider: params.provider,
      model: params.model,
    },
  });
  try {
    const plan = validateAndNormalizeLiveExecutionPlan(raw);
    if (!plan.steps || plan.steps.length === 0) {
      throw new Error('Execution plan must include at least one atomic step.');
    }
    return plan;
  } catch (err) {
    console.warn('[QuestionInterpreter] Failed to normalize live execution plan:', err);
    throw err;
  }
}
