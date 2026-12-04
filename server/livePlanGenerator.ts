import { AIProviderError, Type, type AIProviderId, type StructuredAIRequest, type StructuredAIResult } from './aiProviders.ts';
import { validateAndNormalizeLiveExecutionPlan } from '../src/services/ExecutionPlanner.ts';
import type { ExecutionPlan } from '../src/types/excel.ts';

export const LIVE_EXECUTION_PLAN_SCHEMA: Record<string, unknown> = {
  type: Type.OBJECT,
  properties: {
    title: { type: Type.STRING },
    summary: { type: Type.STRING },
    finalAnswerCell: { type: Type.STRING },
    finalAnswerSummary: { type: Type.STRING },
    steps: {
      type: Type.ARRAY,
      description:
        'Ordered, non-empty array of atomic cell-by-cell operations (minimum 1 step; use 10-60 steps for complex multi-constraint problems).',
      items: {
        type: Type.OBJECT,
        properties: {
          id: { type: Type.STRING },
          stepNumber: { type: Type.INTEGER },
          phase: { type: Type.STRING },
          title: { type: Type.STRING },
          explanation: { type: Type.STRING },
          cell: { type: Type.STRING },
          operation: { type: Type.STRING },
          value: { type: Type.STRING },
          precedentCells: { type: Type.ARRAY, items: { type: Type.STRING } },
        },
        required: [
          'id',
          'stepNumber',
          'phase',
          'title',
          'explanation',
          'cell',
          'operation',
          'value',
          'precedentCells',
        ],
      },
    },
  },
  required: ['title', 'summary', 'finalAnswerCell', 'finalAnswerSummary', 'steps'],
};

export const LIVE_EXECUTION_PLAN_SYSTEM_INSTRUCTION = `You are the SheetCraft Live Auto-Solver architect.
Given ANY user question, word problem, financial scenario, logistics/optimization task, or raw CSV/text dataset, design a clean single-worksheet execution plan that builds the spreadsheet cell by cell from scratch.
CRITICAL RULES:
1. ALWAYS return a JSON object with a NON-EMPTY "steps" array of atomic cell operations ("cell", "operation", "value", "explanation", "phase", "precedentCells"). Never return prose, never refuse, and never return an empty "steps": [] array—even for complex or multi-constraint word/logistics/math problems, break the solution into clean atomic cell steps: setup headers -> inputs values -> intermediate_calc formulas -> final_formula -> summary highlight.
2. phases allowed ONLY: "setup", "inputs", "intermediate_calc", "final_formula", "summary".
3. operations allowed ONLY: "set_header", "set_value", "set_formula", "format_currency", "format_percent", "highlight_answer".
4. cell must be an exact single A1-style coordinate (e.g., "A1", "B2", "C12"). Put titles/headers in row 1-2, labeled inputs clearly, intermediate calculations, and a clear final answer cell.
5. Every "set_formula" value MUST start with "=" and use standard Excel functions supported by HyperFormula (SUM, AVERAGE, MIN, MAX, COUNT, COUNTA, IF, SUMIF, SUMIFS, COUNTIF, COUNTIFS, PMT, PV, FV, NPV, IRR, RATE, NPER, INDEX, MATCH, VLOOKUP, XLOOKUP, ROUND, ABS, IFERROR, SUMPRODUCT). Never use TEXTSPLIT, GROUPBY, PIVOTBY, LAMBDA, or LET.
6. For "set_value" numeric inputs, return pure numeric strings without currency symbols or commas (e.g. "250000", "0.06"). Follow up with "format_currency" or "format_percent" on that cell (with value="") if formatting helps readability.
7. End with a "highlight_answer" step targeting finalAnswerCell (phase="summary", value="") so the final result stands out.
8. List referenced input/intermediate cell coordinates or ranges in precedentCells (e.g. ["B2", "B3", "B4"]) for every formula step.
9. Write warm, clear, tutor-style plain-English explanations explaining WHY each step matters.

SINGLE-SHOT JSON EXAMPLE:
{
  "title": "Simple Margin Calculator",
  "summary": "Compute gross profit and margin % from revenue and cost.",
  "finalAnswerCell": "B4",
  "finalAnswerSummary": "Gross Margin is 40.0% ($40,000 profit on $100,000 revenue).",
  "steps": [
    { "id": "s1", "stepNumber": 1, "phase": "setup", "title": "Revenue Label", "explanation": "Label the revenue input row.", "cell": "A1", "operation": "set_header", "value": "Revenue", "precedentCells": [] },
    { "id": "s2", "stepNumber": 2, "phase": "inputs", "title": "Revenue Input", "explanation": "Enter total sales revenue.", "cell": "B1", "operation": "set_value", "value": "100000", "precedentCells": [] },
    { "id": "s3", "stepNumber": 3, "phase": "setup", "title": "Cost Label", "explanation": "Label the direct cost input row.", "cell": "A2", "operation": "set_header", "value": "Cost", "precedentCells": [] },
    { "id": "s4", "stepNumber": 4, "phase": "inputs", "title": "Cost Input", "explanation": "Enter direct cost.", "cell": "B2", "operation": "set_value", "value": "60000", "precedentCells": [] },
    { "id": "s5", "stepNumber": 5, "phase": "setup", "title": "Gross Profit Label", "explanation": "Label gross profit.", "cell": "A3", "operation": "set_header", "value": "Gross Profit", "precedentCells": [] },
    { "id": "s6", "stepNumber": 6, "phase": "intermediate_calc", "title": "Gross Profit Formula", "explanation": "Subtract Cost from Revenue.", "cell": "B3", "operation": "set_formula", "value": "=B1-B2", "precedentCells": ["B1", "B2"] },
    { "id": "s7", "stepNumber": 7, "phase": "setup", "title": "Margin Label", "explanation": "Label gross margin %.", "cell": "A4", "operation": "set_header", "value": "Gross Margin %", "precedentCells": [] },
    { "id": "s8", "stepNumber": 8, "phase": "final_formula", "title": "Margin Formula", "explanation": "Divide Gross Profit by Revenue.", "cell": "B4", "operation": "set_formula", "value": "=B3/B1", "precedentCells": ["B3", "B1"] },
    { "id": "s9", "stepNumber": 9, "phase": "summary", "title": "Format & Highlight Answer", "explanation": "Format as percentage and highlight final answer.", "cell": "B4", "operation": "highlight_answer", "value": "", "precedentCells": ["B4"] }
  ]
}`;

export interface GenerateLivePlanRetryOptions {
  question: string;
  provider?: AIProviderId;
  model?: string;
  invokeModel: (req: StructuredAIRequest) => Promise<StructuredAIResult<unknown>>;
}

export async function generateLivePlanWithRetry(
  options: GenerateLivePlanRetryOptions,
): Promise<{
  plan: ExecutionPlan;
  usage: StructuredAIResult<unknown>['usage'];
  attempts: number;
}> {
  const { question, provider, model, invokeModel } = options;
  let attemptPrompt = `Solve this problem step by step in a single worksheet:\n${question}`;
  let lastValidationReason = '';
  let lastRawSnippet = '';

  for (let attempt = 0; attempt < 2; attempt++) {
    let result: StructuredAIResult<unknown>;
    try {
      result = await invokeModel({
        provider,
        model,
        maxOutputTokens: 16384,
        systemInstruction: LIVE_EXECUTION_PLAN_SYSTEM_INSTRUCTION,
        prompt: attemptPrompt,
        responseSchema: LIVE_EXECUTION_PLAN_SCHEMA,
      });
    } catch (genErr) {
      if (genErr instanceof AIProviderError && genErr.statusCode === 422 && attempt === 0) {
        lastValidationReason = genErr.message;
        lastRawSnippet = genErr.rawSnippet || '';
        console.warn('[AI /generate-execution-plan] Attempt 1 produced unparseable/empty JSON:', {
          reason: lastValidationReason,
          rawModelOutput: lastRawSnippet,
        });
        attemptPrompt = `CORRECTION REQUIRED: Your previous response failed JSON parsing (${lastValidationReason}). Return ONLY a valid JSON object (no markdown or prose) containing a non-empty "steps" array of atomic cell operations ("cell", "operation", "value", "explanation", "phase", "precedentCells") for:\n${question}`;
        continue;
      }
      throw genErr;
    }

    const rawOutputText = (result.rawText || JSON.stringify(result.data) || '').slice(0, 1200);
    lastRawSnippet = rawOutputText.slice(0, 320);

    try {
      const normalized = validateAndNormalizeLiveExecutionPlan(result.data);
      if (normalized.steps.length > 0) {
        return {
          plan: normalized,
          usage: result.usage,
          attempts: attempt + 1,
        };
      }
      lastValidationReason = 'Execution plan must include at least one atomic step. The model returned 0 candidate steps.';
    } catch (valErr) {
      lastValidationReason =
        valErr instanceof Error ? valErr.message : 'Malformed execution plan output.';
    }

    console.warn(`[AI /generate-execution-plan] Attempt ${attempt + 1} returned 0 valid steps:`, {
      reason: lastValidationReason,
      rawModelOutput: rawOutputText,
    });
    attemptPrompt = `CORRECTION REQUIRED: Your previous response contained 0 valid candidate steps (${lastValidationReason}). Return ONLY a valid JSON object containing a non-empty "steps" array of atomic cell operations ("cell", "operation", "value", "explanation", "phase", "precedentCells") for:\n${question}`;
  }

  console.error('[AI /generate-execution-plan] Exhausted retries. Last raw snippet:', lastRawSnippet);
  throw new AIProviderError(
    `Generated plan could not be validated: ${lastValidationReason}`,
    422,
    true,
    lastRawSnippet,
  );
}
