import express from 'express';
import type { Response } from 'express';
import { AIProviderError, generateStructuredJSON, parseUpstreamAIError, Type, type AIProviderId } from '../aiProviders.ts';
import { createRateLimiter, sanitizeUserPrompt, type RequestWithUser } from '../security.ts';
import { generateLivePlanWithRetry } from '../livePlanGenerator.ts';

const router = express.Router();

const aiRateLimiter = createRateLimiter({
  windowMs: 60 * 1000,
  maxRequests: 45,
  keyPrefix: 'ai',
});

router.use(aiRateLimiter);

function parseProvider(val: unknown): AIProviderId {
  return val === 'openai-compatible' ? 'openai-compatible' : 'gemini';
}

function handleAIError(res: Response, err: unknown): void {
  if (err instanceof AIProviderError) {
    res.status(err.statusCode).json({
      error: err.message,
      retryable: err.retryable,
      ...(err.rawSnippet ? { rawSnippet: err.rawSnippet } : {}),
    });
    return;
  }
  const info = parseUpstreamAIError(err);
  const status = info.message.includes('not configured') ? 503 : info.statusCode;
  res.status(status).json({ error: info.message || 'AI request failed.', retryable: info.isTransient });
}

// 1. AI Spreadsheet Assistant: Natural-language -> complete multi-sheet workbook structure
router.post('/spreadsheet-assistant', async (req: RequestWithUser, res: Response) => {
  try {
    const instruction = sanitizeUserPrompt(req.body?.instruction, 6000);
    const contextSummary = sanitizeUserPrompt(req.body?.workbookContext, 4000);
    const provider = parseProvider(req.body?.provider);
    const model = typeof req.body?.model === 'string' ? req.body.model : undefined;

    if (!instruction) {
      res.status(400).json({ error: 'Please provide an instruction for the AI Spreadsheet Assistant.' });
      return;
    }

    const result = await generateStructuredJSON<{
      title: string;
      summary: string;
      explanation: string;
      auditNotes: string[];
      sheets: Array<{
        name: string;
        description: string;
        headers: string[];
        rows: Array<Array<string | number | boolean>>;
        formulas: Array<{ cell: string; formula: string; explanation: string }>;
      }>;
    }>({
      provider,
      model,
      systemInstruction:
        'You are a senior Excel financial & business modeler. Design clean, multi-sheet Excel workbooks with realistic sample data and valid Excel formulas starting with "=". Ensure formulas reference actual row/column coordinates matching the headers and rows you return. Put calculated formula strings directly in the cell positions in rows (e.g., "=SUM(B2:B10)") AND list key formulas in the formulas array. Never invent fake execution claims.',
      prompt: `User Request: ${instruction}\n${contextSummary ? `\nExisting Workbook Context:\n${contextSummary}` : ''}`,
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          title: { type: Type.STRING },
          summary: { type: Type.STRING },
          explanation: { type: Type.STRING },
          auditNotes: { type: Type.ARRAY, items: { type: Type.STRING } },
          sheets: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                name: { type: Type.STRING },
                description: { type: Type.STRING },
                headers: { type: Type.ARRAY, items: { type: Type.STRING } },
                rows: {
                  type: Type.ARRAY,
                  items: {
                    type: Type.ARRAY,
                    items: { type: Type.STRING },
                  },
                },
                formulas: {
                  type: Type.ARRAY,
                  items: {
                    type: Type.OBJECT,
                    properties: {
                      cell: { type: Type.STRING },
                      formula: { type: Type.STRING },
                      explanation: { type: Type.STRING },
                    },
                    required: ['cell', 'formula', 'explanation'],
                  },
                },
              },
              required: ['name', 'description', 'headers', 'rows', 'formulas'],
            },
          },
        },
        required: ['title', 'summary', 'explanation', 'auditNotes', 'sheets'],
      },
    });

    res.json({
      ...result.data,
      usage: result.usage,
    });
  } catch (err) {
    handleAIError(res, err);
  }
});

// 2. Formula Engineering Lab
router.post('/formula-lab', async (req: RequestWithUser, res: Response) => {
  try {
    const mode = sanitizeUserPrompt(req.body?.mode || 'generate', 40);
    const input = sanitizeUserPrompt(req.body?.input, 4000);
    const sheetContext = sanitizeUserPrompt(req.body?.sheetContext, 3000);
    const provider = parseProvider(req.body?.provider);
    const model = typeof req.body?.model === 'string' ? req.body.model : undefined;

    if (!input) {
      res.status(400).json({ error: 'Please provide a formula or natural-language requirement.' });
      return;
    }

    const result = await generateStructuredJSON<{
      modernFormula: string;
      legacyFormula: string;
      explanation: string;
      inputAssumptions: string[];
      expectedOutput: string;
      compatibility: string;
      dependencies: string[];
      optimizationNotes: string;
    }>({
      provider,
      model,
      systemInstruction:
        'You are an Excel Formula Architect. Support Excel 365 modern functions (LET, LAMBDA, MAP, REDUCE, SCAN, BYROW, BYCOL, FILTER, SORT, SORTBY, UNIQUE, XLOOKUP, XMATCH, TEXTSPLIT, TEXTBEFORE, TEXTAFTER, TAKE, DROP, CHOOSECOLS, VSTACK, HSTACK, GROUPBY, PIVOTBY, SEQUENCE) and traditional functions (SUM, SUMIFS, COUNTIFS, INDEX, MATCH, VLOOKUP, SUMPRODUCT, IFERROR, SUBTOTAL, AGGREGATE). Return accurate formulas starting with "=", clear explanations, assumptions, legacy fallbacks, and cell dependencies. Do not claim external execution.',
      prompt: `Operation Mode: ${mode}\nUser Input: ${input}\n${sheetContext ? `\nActive Sheet Context:\n${sheetContext}` : ''}`,
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          modernFormula: { type: Type.STRING },
          legacyFormula: { type: Type.STRING },
          explanation: { type: Type.STRING },
          inputAssumptions: { type: Type.ARRAY, items: { type: Type.STRING } },
          expectedOutput: { type: Type.STRING },
          compatibility: { type: Type.STRING },
          dependencies: { type: Type.ARRAY, items: { type: Type.STRING } },
          optimizationNotes: { type: Type.STRING },
        },
        required: [
          'modernFormula',
          'legacyFormula',
          'explanation',
          'inputAssumptions',
          'expectedOutput',
          'compatibility',
          'dependencies',
          'optimizationNotes',
        ],
      },
    });

    res.json({
      ...result.data,
      usage: result.usage,
    });
  } catch (err) {
    handleAIError(res, err);
  }
});

// 3. Solve Assessment Question (for AI Workbench & 10k Engine AI-Verified Mode)
router.post('/solve-question', async (req: RequestWithUser, res: Response) => {
  try {
    const promptText = sanitizeUserPrompt(req.body?.prompt, 3000);
    const headers = Array.isArray(req.body?.headers) ? req.body.headers.slice(0, 20) : [];
    const sampleRows = Array.isArray(req.body?.sampleRows) ? req.body.sampleRows.slice(0, 15) : [];
    const provider = parseProvider(req.body?.provider);
    const model = typeof req.body?.model === 'string' ? req.body.model : undefined;

    if (!promptText) {
      res.status(400).json({ error: 'Question prompt is required.' });
      return;
    }

    const result = await generateStructuredJSON<{
      modernFormula: string;
      legacyFormula: string;
      explanation: string;
      expectedOutput: string;
      compatibility: string;
      inputAssumptions: string[];
    }>({
      provider,
      model,
      systemInstruction:
        'You solve Excel spreadsheet assessment problems accurately. Provide a modern Excel 365 formula, a compatible legacy Excel formula (so local evaluators can compute it when possible), a concise explanation, assumptions, and expected output description.',
      prompt: `Question: ${promptText}\nHeaders: ${JSON.stringify(headers)}\nSample Rows: ${JSON.stringify(sampleRows)}`,
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          modernFormula: { type: Type.STRING },
          legacyFormula: { type: Type.STRING },
          explanation: { type: Type.STRING },
          expectedOutput: { type: Type.STRING },
          compatibility: { type: Type.STRING },
          inputAssumptions: { type: Type.ARRAY, items: { type: Type.STRING } },
        },
        required: ['modernFormula', 'legacyFormula', 'explanation', 'expectedOutput', 'compatibility', 'inputAssumptions'],
      },
    });

    res.json({
      ...result.data,
      usage: result.usage,
    });
  } catch (err) {
    handleAIError(res, err);
  }
});

// 4. Analytics Insights & Forecast Commentary (clearly separated from computed math)
router.post('/analytics-insights', async (req: RequestWithUser, res: Response) => {
  try {
    const summaryPayload = sanitizeUserPrompt(JSON.stringify(req.body?.statsSummary || {}), 5000);
    const provider = parseProvider(req.body?.provider);
    const model = typeof req.body?.model === 'string' ? req.body.model : undefined;

    const result = await generateStructuredJSON<{
      executiveSummary: string;
      keyDrivers: string[];
      anomaliesAndRisks: string[];
      forecastCommentary: string;
      recommendedNextSteps: string[];
    }>({
      provider,
      model,
      systemInstruction:
        'You are a financial and operational data analyst. Interpret ONLY the provided computed workbook statistics. Clearly distinguish AI-generated interpretations and forward-looking commentary from actual calculated figures.',
      prompt: `Computed Workbook Statistics:\n${summaryPayload}`,
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          executiveSummary: { type: Type.STRING },
          keyDrivers: { type: Type.ARRAY, items: { type: Type.STRING } },
          anomaliesAndRisks: { type: Type.ARRAY, items: { type: Type.STRING } },
          forecastCommentary: { type: Type.STRING },
          recommendedNextSteps: { type: Type.ARRAY, items: { type: Type.STRING } },
        },
        required: ['executiveSummary', 'keyDrivers', 'anomaliesAndRisks', 'forecastCommentary', 'recommendedNextSteps'],
      },
    });

    res.json({
      ...result.data,
      usage: result.usage,
    });
  } catch (err) {
    handleAIError(res, err);
  }
});

// 5. Automation Script Generator (VBA / Office Scripts / Power Query M)
router.post('/automation-script', async (req: RequestWithUser, res: Response) => {
  try {
    const goal = sanitizeUserPrompt(req.body?.goal, 4000);
    const targetPlatform = sanitizeUserPrompt(req.body?.targetPlatform || 'office-scripts', 40);
    const workbookSummary = sanitizeUserPrompt(req.body?.workbookSummary, 2500);
    const provider = parseProvider(req.body?.provider);
    const model = typeof req.body?.model === 'string' ? req.body.model : undefined;

    if (!goal) {
      res.status(400).json({ error: 'Please describe the automation workflow you want to generate.' });
      return;
    }

    const result = await generateStructuredJSON<{
      title: string;
      scriptCode: string;
      explanation: string;
      securityWarnings: string[];
      reviewChecklist: string[];
      executionRequirements: string;
    }>({
      provider,
      model,
      systemInstruction:
        'You generate clean, safe spreadsheet automation code for Excel VBA, Microsoft Office Scripts (TypeScript), or Power Query M. Always include clear comments, security warnings (e.g., macro security, file permissions, non-destructive backups), a human review checklist, and explicit Microsoft 365 / Desktop Excel requirements. Never claim the script has been executed.',
      prompt: `Target Platform: ${targetPlatform}\nAutomation Goal: ${goal}\n${workbookSummary ? `Workbook Context:\n${workbookSummary}` : ''}`,
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          title: { type: Type.STRING },
          scriptCode: { type: Type.STRING },
          explanation: { type: Type.STRING },
          securityWarnings: { type: Type.ARRAY, items: { type: Type.STRING } },
          reviewChecklist: { type: Type.ARRAY, items: { type: Type.STRING } },
          executionRequirements: { type: Type.STRING },
        },
        required: ['title', 'scriptCode', 'explanation', 'securityWarnings', 'reviewChecklist', 'executionRequirements'],
      },
    });

    res.json({
      ...result.data,
      usage: result.usage,
    });
  } catch (err) {
    handleAIError(res, err);
  }
});

// 6. Autonomous Step-by-Step Question Interpreter & Cell-by-Cell Execution Planner
router.post('/step-execution-plan', async (req: RequestWithUser, res: Response) => {
  try {
    const question = sanitizeUserPrompt(req.body?.question, 8000);
    const clarificationAnswer = sanitizeUserPrompt(req.body?.clarificationAnswer, 2000);
    const workbookContext = sanitizeUserPrompt(req.body?.workbookContext, 4000);
    const provider = parseProvider(req.body?.provider);
    const model = typeof req.body?.model === 'string' ? req.body.model : undefined;

    if (!question) {
      res.status(400).json({ error: 'Please provide an Excel question or task to solve step by step.' });
      return;
    }

    const result = await generateStructuredJSON<{
      title: string;
      workbookName: string;
      interpretation: {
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
      };
      operations: Array<{
        sheetName: string;
        cellRef: string;
        operationType: 'create-sheet' | 'enter-header' | 'enter-data' | 'enter-formula' | 'apply-format';
        valueType: 'string' | 'number' | 'boolean' | 'formula';
        value: string;
        numberFormat: 'general' | 'number' | 'currency' | 'percent' | 'date' | 'text';
        bold: boolean;
        simpleExplanation: string;
        technicalExplanation: string;
        formulaReason: string;
        commonErrors: string;
        expectedOutput: string;
      }>;
      summaryNotes: string[];
      chartSuggestion?: {
        sheetName: string;
        labelCol: number;
        valueCol: number;
        title: string;
      };
    }>({
      provider,
      model,
      maxOutputTokens: 16384,
      systemInstruction: `You are an Autonomous Excel Tutor, Question Interpreter, and Step-by-Step Workbook Operator.
Given an Excel problem:
1. First interpret the entire question carefully: identify taskSummary, expectedOutcome, suppliedDataSummary, requiredFunctions, requiredWorksheets, targetRanges, assumptions, missingInformation, and verificationStrategy.
2. Only set needsClarification=true if critical input data is genuinely missing and cannot be solved without user input. When the question supplies the table or data (or asks for a standard model with clear specs), set needsClarification=false and build the complete step-by-step operations plan!
3. Break the entire workbook construction into an ordered, atomic cell-by-cell sequence of operations:
   - Start with one "create-sheet" operation per worksheet (cellRef="A1", value=sheetName, valueType="string").
   - Next, emit every header cell ("enter-header") left-to-right (e.g. A1, B1, C1, D1...).
   - Next, emit every supplied data cell ("enter-data") row-by-row. Numeric values must have valueType="number" and numeric string value (e.g. "50000" without commas).
   - Next, emit every calculated formula cell ("enter-formula") in exact dependency order! Every formula MUST start with "=" and reference the exact cell coordinates you populated (e.g. "=B2*C2", "=SUM(D2:D5)", "=AVERAGE(D2:D5)", "=INDEX(A2:A5, MATCH(MAX(D2:D5), D2:D5, 0))", "=D2/$D$6").
   - Prefer standard Excel functions supported by both Microsoft Excel and HyperFormula (SUM, AVERAGE, MIN, MAX, COUNT, IF, SUMIFS, INDEX/MATCH, VLOOKUP, XLOOKUP, ROUND) so every formula can be independently calculated and verified! When Excel 365 dynamic arrays are explicitly needed, provide them accurately.
   - Include any summary label cells ("enter-header" or "enter-data", e.g. "Total Revenue", "Average Revenue", "Highest Product", "Lowest Product") before their adjacent formula cells so every label and calculation is visible step by step.
4. Keep sheet names <= 31 characters with no invalid characters.
5. For EVERY operation, write a clear beginner-friendly simpleExplanation, an advanced technicalExplanation, formulaReason, commonErrors, and expectedOutput.`,
      prompt: `Excel Question:\n${question}${clarificationAnswer ? `\n\nUser Clarification:\n${clarificationAnswer}` : ''}${workbookContext ? `\n\nActive Workbook Context (use only if the question references the active workbook):\n${workbookContext}` : ''}`,
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          title: { type: Type.STRING },
          workbookName: { type: Type.STRING },
          interpretation: {
            type: Type.OBJECT,
            properties: {
              taskSummary: { type: Type.STRING },
              expectedOutcome: { type: Type.STRING },
              suppliedDataSummary: { type: Type.STRING },
              requiredFunctions: { type: Type.ARRAY, items: { type: Type.STRING } },
              requiredWorksheets: { type: Type.ARRAY, items: { type: Type.STRING } },
              targetRanges: { type: Type.ARRAY, items: { type: Type.STRING } },
              assumptions: { type: Type.ARRAY, items: { type: Type.STRING } },
              missingInformation: { type: Type.ARRAY, items: { type: Type.STRING } },
              needsClarification: { type: Type.BOOLEAN },
              clarificationQuestions: { type: Type.ARRAY, items: { type: Type.STRING } },
              verificationStrategy: { type: Type.STRING },
            },
            required: [
              'taskSummary',
              'expectedOutcome',
              'suppliedDataSummary',
              'requiredFunctions',
              'requiredWorksheets',
              'targetRanges',
              'assumptions',
              'missingInformation',
              'needsClarification',
              'clarificationQuestions',
              'verificationStrategy',
            ],
          },
          operations: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                sheetName: { type: Type.STRING },
                cellRef: { type: Type.STRING },
                operationType: { type: Type.STRING },
                valueType: { type: Type.STRING },
                value: { type: Type.STRING },
                numberFormat: { type: Type.STRING },
                bold: { type: Type.BOOLEAN },
                simpleExplanation: { type: Type.STRING },
                technicalExplanation: { type: Type.STRING },
                formulaReason: { type: Type.STRING },
                commonErrors: { type: Type.STRING },
                expectedOutput: { type: Type.STRING },
              },
              required: [
                'sheetName',
                'cellRef',
                'operationType',
                'valueType',
                'value',
                'numberFormat',
                'bold',
                'simpleExplanation',
                'technicalExplanation',
                'formulaReason',
                'commonErrors',
                'expectedOutput',
              ],
            },
          },
          summaryNotes: { type: Type.ARRAY, items: { type: Type.STRING } },
          chartSuggestion: {
            type: Type.OBJECT,
            properties: {
              sheetName: { type: Type.STRING },
              labelCol: { type: Type.INTEGER },
              valueCol: { type: Type.INTEGER },
              title: { type: Type.STRING },
            },
            required: ['sheetName', 'labelCol', 'valueCol', 'title'],
          },
        },
        required: ['title', 'workbookName', 'interpretation', 'operations', 'summaryNotes'],
      },
    });

    res.json({
      ...result.data,
      usage: result.usage,
    });
  } catch (err) {
    handleAIError(res, err);
  }
});

// 7. Live Auto-Solver Execution Plan Generator
router.post('/generate-execution-plan', async (req: RequestWithUser, res: Response) => {
  try {
    const question = sanitizeUserPrompt(req.body?.question, 10000);
    const provider = parseProvider(req.body?.provider);
    const model = typeof req.body?.model === 'string' ? req.body.model : undefined;

    if (!question) {
      res.status(400).json({ error: 'Please paste a question, problem, or dataset to solve.' });
      return;
    }

    const { plan, usage } = await generateLivePlanWithRetry({
      question,
      provider,
      model,
      invokeModel: (aiReq) => generateStructuredJSON(aiReq),
    });

    res.json({
      ...plan,
      usage,
    });
  } catch (err) {
    handleAIError(res, err);
  }
});

export default router;
