import test from 'node:test';
import assert from 'node:assert/strict';
import {
  createBlankStepWorkbook,
  createInitialExecutionRecords,
  expandPrecedentRefs,
  getNextRowEndIndex,
  getNextSheetEndIndex,
  normalizeExecutionPlan,
  validateAndNormalizeLiveExecutionPlan,
  type RawStepPlanPayload,
} from '../src/services/ExecutionPlanner.ts';
import { executeCellOperation, revertCellOperation } from '../src/services/CellOperationService.ts';
import {
  buildStepAuditCsvContent,
  summarizeExecutionSession,
} from '../src/services/ExecutionAuditService.ts';
import {
  computeLiveStepTimings,
  evaluatePracticeAttempt,
  HumanPacedStepRunner,
  resolveStepDelayMs,
} from '../src/services/StepExecutionEngine.ts';
import { evaluateWorkbook } from '../src/utils/formulaEngine.ts';
import { generateLivePlanWithRetry } from '../server/livePlanGenerator.ts';
import { AIProviderError } from '../server/aiProviders.ts';

const ACCEPTANCE_RAW_PLAN: RawStepPlanPayload = {
  title: 'Shop Sales Revenue & Contribution Analysis',
  workbookName: 'Shop_Sales_Analysis',
  interpretation: {
    taskSummary:
      'Compute per-product revenue, total revenue, average revenue, highest & lowest revenue products, and percentage share.',
    expectedOutcome: 'Completed Sales table with verified formulas and KPI summary rows.',
    suppliedDataSummary: 'Laptop (5 x 50,000), Phone (10 x 20,000), Tablet (8 x 15,000), Printer (4 x 12,000).',
    requiredFunctions: ['SUM', 'AVERAGE', 'MAX', 'MIN', 'INDEX', 'MATCH'],
    requiredWorksheets: ['Sales'],
    targetRanges: ['A1:E5', 'B7:B10'],
    assumptions: ['All prices are unit prices in base currency.'],
    missingInformation: [],
    needsClarification: false,
    clarificationQuestions: [],
    verificationStrategy: 'Evaluate all formulas with HyperFormula and independently cross-check aggregates.',
  },
  operations: [
    // Headers (row 1 -> row index 0)
    { sheetName: 'Sales', cellRef: 'A1', operationType: 'enter-header', valueType: 'string', value: 'Product', numberFormat: 'text', bold: true, simpleExplanation: 'Add Product column header.', technicalExplanation: 'Header at A1', formulaReason: 'Identifies each item.', commonErrors: 'Avoid blank headers.', expectedOutput: 'Product' },
    { sheetName: 'Sales', cellRef: 'B1', operationType: 'enter-header', valueType: 'string', value: 'Quantity', numberFormat: 'text', bold: true, simpleExplanation: 'Add Quantity column header.', technicalExplanation: 'Header at B1', formulaReason: 'Units sold column.', commonErrors: 'Avoid text in qty.', expectedOutput: 'Quantity' },
    { sheetName: 'Sales', cellRef: 'C1', operationType: 'enter-header', valueType: 'string', value: 'Unit Price', numberFormat: 'text', bold: true, simpleExplanation: 'Add Unit Price column header.', technicalExplanation: 'Header at C1', formulaReason: 'Price per unit column.', commonErrors: 'Avoid currency symbols inside numeric input.', expectedOutput: 'Unit Price' },
    { sheetName: 'Sales', cellRef: 'D1', operationType: 'enter-header', valueType: 'string', value: 'Revenue', numberFormat: 'text', bold: true, simpleExplanation: 'Add Revenue column header.', technicalExplanation: 'Header at D1', formulaReason: 'Calculated column.', commonErrors: 'Keep formula references aligned.', expectedOutput: 'Revenue' },
    { sheetName: 'Sales', cellRef: 'E1', operationType: 'enter-header', valueType: 'string', value: '% Share', numberFormat: 'text', bold: true, simpleExplanation: 'Add % Share column header.', technicalExplanation: 'Header at E1', formulaReason: 'Percentage share column.', commonErrors: 'Lock total reference with $.', expectedOutput: '% Share' },

    // Data rows (rows 2..5)
    { sheetName: 'Sales', cellRef: 'A2', operationType: 'enter-data', valueType: 'string', value: 'Laptop', numberFormat: 'text', bold: false, simpleExplanation: 'Enter Laptop.', technicalExplanation: 'String Laptop in A2', formulaReason: 'Product label', commonErrors: 'Check spelling.', expectedOutput: 'Laptop' },
    { sheetName: 'Sales', cellRef: 'B2', operationType: 'enter-data', valueType: 'number', value: '5', numberFormat: 'number', bold: false, simpleExplanation: 'Enter Laptop qty 5.', technicalExplanation: 'Numeric 5 in B2', formulaReason: 'Input qty', commonErrors: 'Use numeric type.', expectedOutput: '5' },
    { sheetName: 'Sales', cellRef: 'C2', operationType: 'enter-data', valueType: 'number', value: '50000', numberFormat: 'currency', bold: false, simpleExplanation: 'Enter Laptop price 50000.', technicalExplanation: 'Numeric 50000 in C2', formulaReason: 'Input price', commonErrors: 'Do not format as text.', expectedOutput: '50000' },

    { sheetName: 'Sales', cellRef: 'A3', operationType: 'enter-data', valueType: 'string', value: 'Phone', numberFormat: 'text', bold: false, simpleExplanation: 'Enter Phone.', technicalExplanation: 'String Phone in A3', formulaReason: 'Product label', commonErrors: 'Check spelling.', expectedOutput: 'Phone' },
    { sheetName: 'Sales', cellRef: 'B3', operationType: 'enter-data', valueType: 'number', value: '10', numberFormat: 'number', bold: false, simpleExplanation: 'Enter Phone qty 10.', technicalExplanation: 'Numeric 10 in B3', formulaReason: 'Input qty', commonErrors: 'Use numeric type.', expectedOutput: '10' },
    { sheetName: 'Sales', cellRef: 'C3', operationType: 'enter-data', valueType: 'number', value: '20000', numberFormat: 'currency', bold: false, simpleExplanation: 'Enter Phone price 20000.', technicalExplanation: 'Numeric 20000 in C3', formulaReason: 'Input price', commonErrors: 'Use numeric type.', expectedOutput: '20000' },

    { sheetName: 'Sales', cellRef: 'A4', operationType: 'enter-data', valueType: 'string', value: 'Tablet', numberFormat: 'text', bold: false, simpleExplanation: 'Enter Tablet.', technicalExplanation: 'String Tablet in A4', formulaReason: 'Product label', commonErrors: 'Check spelling.', expectedOutput: 'Tablet' },
    { sheetName: 'Sales', cellRef: 'B4', operationType: 'enter-data', valueType: 'number', value: '8', numberFormat: 'number', bold: false, simpleExplanation: 'Enter Tablet qty 8.', technicalExplanation: 'Numeric 8 in B4', formulaReason: 'Input qty', commonErrors: 'Use numeric type.', expectedOutput: '8' },
    { sheetName: 'Sales', cellRef: 'C4', operationType: 'enter-data', valueType: 'number', value: '15000', numberFormat: 'currency', bold: false, simpleExplanation: 'Enter Tablet price 15000.', technicalExplanation: 'Numeric 15000 in C4', formulaReason: 'Input price', commonErrors: 'Use numeric type.', expectedOutput: '15000' },

    { sheetName: 'Sales', cellRef: 'A5', operationType: 'enter-data', valueType: 'string', value: 'Printer', numberFormat: 'text', bold: false, simpleExplanation: 'Enter Printer.', technicalExplanation: 'String Printer in A5', formulaReason: 'Product label', commonErrors: 'Check spelling.', expectedOutput: 'Printer' },
    { sheetName: 'Sales', cellRef: 'B5', operationType: 'enter-data', valueType: 'number', value: '4', numberFormat: 'number', bold: false, simpleExplanation: 'Enter Printer qty 4.', technicalExplanation: 'Numeric 4 in B5', formulaReason: 'Input qty', commonErrors: 'Use numeric type.', expectedOutput: '4' },
    { sheetName: 'Sales', cellRef: 'C5', operationType: 'enter-data', valueType: 'number', value: '12000', numberFormat: 'currency', bold: false, simpleExplanation: 'Enter Printer price 12000.', technicalExplanation: 'Numeric 12000 in C5', formulaReason: 'Input price', commonErrors: 'Use numeric type.', expectedOutput: '12000' },

    // Row revenues
    { sheetName: 'Sales', cellRef: 'D2', operationType: 'enter-formula', valueType: 'formula', value: '=B2*C2', numberFormat: 'currency', bold: false, simpleExplanation: 'Multiply Laptop qty by unit price.', technicalExplanation: 'Product of B2 and C2', formulaReason: 'Revenue equals Quantity multiplied by Unit Price.', commonErrors: 'Keep same row indices.', expectedOutput: '250000' },
    { sheetName: 'Sales', cellRef: 'D3', operationType: 'enter-formula', valueType: 'formula', value: '=B3*C3', numberFormat: 'currency', bold: false, simpleExplanation: 'Multiply Phone qty by unit price.', technicalExplanation: 'Product of B3 and C3', formulaReason: 'Revenue equals Quantity multiplied by Unit Price.', commonErrors: 'Keep same row indices.', expectedOutput: '200000' },
    { sheetName: 'Sales', cellRef: 'D4', operationType: 'enter-formula', valueType: 'formula', value: '=B4*C4', numberFormat: 'currency', bold: false, simpleExplanation: 'Multiply Tablet qty by unit price.', technicalExplanation: 'Product of B4 and C4', formulaReason: 'Revenue equals Quantity multiplied by Unit Price.', commonErrors: 'Keep same row indices.', expectedOutput: '120000' },
    { sheetName: 'Sales', cellRef: 'D5', operationType: 'enter-formula', valueType: 'formula', value: '=B5*C5', numberFormat: 'currency', bold: false, simpleExplanation: 'Multiply Printer qty by unit price.', technicalExplanation: 'Product of B5 and C5', formulaReason: 'Revenue equals Quantity multiplied by Unit Price.', commonErrors: 'Keep same row indices.', expectedOutput: '48000' },

    // Summary rows
    { sheetName: 'Sales', cellRef: 'A7', operationType: 'enter-header', valueType: 'string', value: 'Total Business Revenue', numberFormat: 'text', bold: true, simpleExplanation: 'Label total business revenue.', technicalExplanation: 'Label A7', formulaReason: 'Summary label.', commonErrors: 'None.', expectedOutput: 'Total Business Revenue' },
    { sheetName: 'Sales', cellRef: 'B7', operationType: 'enter-formula', valueType: 'formula', value: '=SUM(D2:D5)', numberFormat: 'currency', bold: true, simpleExplanation: 'Sum all product revenues.', technicalExplanation: 'SUM over D2:D5', formulaReason: 'Aggregates total revenue across all products.', commonErrors: 'Verify range D2:D5.', expectedOutput: '618000' },

    { sheetName: 'Sales', cellRef: 'A8', operationType: 'enter-header', valueType: 'string', value: 'Average Revenue', numberFormat: 'text', bold: true, simpleExplanation: 'Label average revenue.', technicalExplanation: 'Label A8', formulaReason: 'Summary label.', commonErrors: 'None.', expectedOutput: 'Average Revenue' },
    { sheetName: 'Sales', cellRef: 'B8', operationType: 'enter-formula', valueType: 'formula', value: '=AVERAGE(D2:D5)', numberFormat: 'currency', bold: false, simpleExplanation: 'Compute mean revenue.', technicalExplanation: 'AVERAGE over D2:D5', formulaReason: 'Computes arithmetic mean across products.', commonErrors: 'Do not include total cell.', expectedOutput: '154500' },

    { sheetName: 'Sales', cellRef: 'A9', operationType: 'enter-header', valueType: 'string', value: 'Highest Revenue Product', numberFormat: 'text', bold: true, simpleExplanation: 'Label highest product.', technicalExplanation: 'Label A9', formulaReason: 'Summary label.', commonErrors: 'None.', expectedOutput: 'Highest Revenue Product' },
    { sheetName: 'Sales', cellRef: 'B9', operationType: 'enter-formula', valueType: 'formula', value: '=INDEX(A2:A5,MATCH(MAX(D2:D5),D2:D5,0))', numberFormat: 'text', bold: false, simpleExplanation: 'Find product with highest revenue.', technicalExplanation: 'INDEX/MATCH MAX lookup', formulaReason: 'Finds position of maximum revenue and returns product name.', commonErrors: 'Use 0 for exact match.', expectedOutput: 'Laptop' },

    { sheetName: 'Sales', cellRef: 'A10', operationType: 'enter-header', valueType: 'string', value: 'Lowest Revenue Product', numberFormat: 'text', bold: true, simpleExplanation: 'Label lowest product.', technicalExplanation: 'Label A10', formulaReason: 'Summary label.', commonErrors: 'None.', expectedOutput: 'Lowest Revenue Product' },
    { sheetName: 'Sales', cellRef: 'B10', operationType: 'enter-formula', valueType: 'formula', value: '=INDEX(A2:A5,MATCH(MIN(D2:D5),D2:D5,0))', numberFormat: 'text', bold: false, simpleExplanation: 'Find product with lowest revenue.', technicalExplanation: 'INDEX/MATCH MIN lookup', formulaReason: 'Finds position of minimum revenue and returns product name.', commonErrors: 'Use 0 for exact match.', expectedOutput: 'Printer' },

    // % Share column
    { sheetName: 'Sales', cellRef: 'E2', operationType: 'enter-formula', valueType: 'formula', value: '=D2/$B$7', numberFormat: 'percent', bold: false, simpleExplanation: 'Calculate Laptop revenue share.', technicalExplanation: 'D2 divided by absolute $B$7', formulaReason: 'Percentage contribution of Laptop.', commonErrors: 'Must lock $B$7.', expectedOutput: '0.40453' },
    { sheetName: 'Sales', cellRef: 'E3', operationType: 'enter-formula', valueType: 'formula', value: '=D3/$B$7', numberFormat: 'percent', bold: false, simpleExplanation: 'Calculate Phone revenue share.', technicalExplanation: 'D3 divided by absolute $B$7', formulaReason: 'Percentage contribution of Phone.', commonErrors: 'Must lock $B$7.', expectedOutput: '0.32362' },
    { sheetName: 'Sales', cellRef: 'E4', operationType: 'enter-formula', valueType: 'formula', value: '=D4/$B$7', numberFormat: 'percent', bold: false, simpleExplanation: 'Calculate Tablet revenue share.', technicalExplanation: 'D4 divided by absolute $B$7', formulaReason: 'Percentage contribution of Tablet.', commonErrors: 'Must lock $B$7.', expectedOutput: '0.19417' },
    { sheetName: 'Sales', cellRef: 'E5', operationType: 'enter-formula', valueType: 'formula', value: '=D5/$B$7', numberFormat: 'percent', bold: false, simpleExplanation: 'Calculate Printer revenue share.', technicalExplanation: 'D5 divided by absolute $B$7', formulaReason: 'Percentage contribution of Printer.', commonErrors: 'Must lock $B$7.', expectedOutput: '0.07767' },
  ],
  summaryNotes: ['All formulas verified atomically.'],
  chartSuggestion: { sheetName: 'Sales', labelCol: 0, valueCol: 3, title: 'Revenue by Product' },
};

test('Acceptance Test: Autonomous Step-by-Step Solver executes 4-product sales task cell-by-cell and verifies outputs', () => {
  const plan = normalizeExecutionPlan(ACCEPTANCE_RAW_PLAN, 'Shop sales task');
  // 1 create-sheet prepended automatically + 33 operations = 34
  assert.equal(plan.operations.length, 34);
  assert.equal(plan.operations[0].operationType, 'create-sheet');
  assert.equal(plan.operations[0].sheetName, 'Sales');

  let wb = createBlankStepWorkbook(plan);
  const records = createInitialExecutionRecords(plan);

  for (let i = 0; i < records.length; i++) {
    const res = executeCellOperation(wb, records[i]);
    wb = res.nextWorkbook;
    records[i] = res.record;
    assert.equal(records[i].status, 'completed', `Step ${i + 1} failed: ${records[i].errorMessage}`);
  }

  const byRef = new Map(records.map((r) => [r.cellRef, r]));
  assert.equal(byRef.get('D2')?.actualOutput, 250000);
  assert.equal(byRef.get('D3')?.actualOutput, 200000);
  assert.equal(byRef.get('D4')?.actualOutput, 120000);
  assert.equal(byRef.get('D5')?.actualOutput, 48000);
  assert.equal(byRef.get('B7')?.actualOutput, 618000);
  assert.equal(byRef.get('B7')?.verificationStatus, 'verified-engine');
  assert.match(byRef.get('B7')?.crossCheckNote || '', /exact match/i);
  assert.equal(byRef.get('B8')?.actualOutput, 154500);
  assert.equal(byRef.get('B9')?.actualOutput, 'Laptop');
  assert.equal(byRef.get('B10')?.actualOutput, 'Printer');
  assert.ok(Math.abs(Number(byRef.get('E2')?.actualOutput) - 250000 / 618000) < 1e-6);

  // Practice formula equivalence check on D2 (=C2*B2 matches =B2*C2)
  const d2Op = byRef.get('D2')!;
  const practiceCheck = evaluatePracticeAttempt('=C2*B2', d2Op, wb);
  assert.equal(practiceCheck.matched, true);

  // Revert last step (Previous Step)
  const lastIdx = records.length - 1;
  const reverted = revertCellOperation(wb, records[lastIdx]);
  assert.equal(reverted.revertedRecord.status, 'pending');
  assert.equal(reverted.nextWorkbook.sheets[0].rows[4][4], null);

  // Audit summary and CSV injection neutralization
  const summary = summarizeExecutionSession(records);
  assert.equal(summary.total, 34);
  assert.equal(summary.completed, 34);
  assert.equal(summary.verifiedFormulaCount, 12);

  const csv = buildStepAuditCsvContent(plan, records);
  assert.ok(csv.includes("'=SUM(D2:D5)"));
});

test('StepExecutionEngine: batching helpers, speed presets, honest Excel 365 & error classification', () => {
  const plan = normalizeExecutionPlan(
    {
      title: 'Edge Cases',
      workbookName: 'EdgeCases',
      interpretation: { requiredWorksheets: ['Sheet1', 'Summary'] },
      operations: [
        { sheetName: 'Sheet1', cellRef: 'A1', operationType: 'enter-header', valueType: 'string', value: 'Val' },
        { sheetName: 'Sheet1', cellRef: 'B1', operationType: 'enter-header', valueType: 'string', value: 'Res' },
        { sheetName: 'Sheet1', cellRef: 'A2', operationType: 'enter-data', valueType: 'number', value: '10' },
        { sheetName: 'Sheet1', cellRef: 'B2', operationType: 'enter-formula', valueType: 'formula', value: '=A2/0' },
        { sheetName: 'Summary', cellRef: 'A1', operationType: 'enter-formula', valueType: 'formula', value: '=TEXTSPLIT("a,b",",")' },
      ],
    },
    'Edge case test',
  );

  assert.equal(resolveStepDelayMs('very-slow', 0), 5000);
  assert.equal(resolveStepDelayMs('custom', 15000), 15000);
  assert.equal(resolveStepDelayMs('instant', 3000), 0);

  // Row and worksheet boundaries
  assert.equal(getNextRowEndIndex(plan.operations, 0), 2); // create-sheet -> row 0 (A1, B1)
  assert.equal(getNextSheetEndIndex(plan.operations, 0), 4); // Sheet1 ends at index 4

  let wb = createBlankStepWorkbook(plan);
  const records = createInitialExecutionRecords(plan);
  for (let i = 0; i < records.length; i++) {
    const res = executeCellOperation(wb, records[i]);
    wb = res.nextWorkbook;
    records[i] = res.record;
  }

  // Division by zero honestly fails
  const divZeroRec = records.find((r) => r.cellRef === 'B2')!;
  assert.equal(divZeroRec.status, 'failed');
  assert.equal(divZeroRec.verificationStatus, 'failed');
  assert.equal(divZeroRec.actualOutput, '#DIV/0!');

  // Excel 365 dynamic array honestly labeled native-excel-required
  const textSplitRec = records.find(
    (r) => r.sheetName === 'Summary' && r.cellRef === 'A1' && r.operationType === 'enter-formula',
  )!;
  assert.equal(textSplitRec.status, 'completed');
  assert.equal(textSplitRec.verificationStatus, 'native-excel-required');
});

test('Live Auto-Solver: validates/normalizes ExecutionPlan, expands range precedents, and rejects invalid formulas/cells', () => {
  assert.deepEqual(expandPrecedentRefs(['B2:B4', '$C$2']), ['B2', 'B3', 'B4', 'C2']);

  const plan = validateAndNormalizeLiveExecutionPlan({
    title: 'Loan Amortization Model',
    summary: 'Compute monthly mortgage payment and total interest.',
    finalAnswerCell: 'B8',
    finalAnswerSummary: 'Monthly payment computed via PMT and total interest verified.',
    steps: [
      { id: 's1', stepNumber: 1, phase: 'setup', title: 'Header', explanation: 'Add label', cell: 'A1', operation: 'set_header', value: 'Parameter', precedentCells: [] },
      { id: 's2', stepNumber: 2, phase: 'inputs', title: 'Principal', explanation: 'Set loan principal', cell: 'B2', operation: 'set_value', value: '250000', precedentCells: [] },
      { id: 's3', stepNumber: 3, phase: 'inputs', title: 'Rate', explanation: 'Set annual rate', cell: 'B3', operation: 'set_value', value: 0.06, precedentCells: [] },
      { id: 's4', stepNumber: 4, phase: 'inputs', title: 'Months', explanation: 'Set term months', cell: 'B4', operation: 'set_value', value: 360, precedentCells: [] },
      { id: 's5', stepNumber: 5, phase: 'final_formula', title: 'Monthly Payment', explanation: 'PMT calculation', cell: 'B8', operation: 'set_formula', value: '=PMT(B3/12,B4,-B2)', precedentCells: [] },
    ],
  });

  assert.equal(plan.steps.length, 5);
  assert.equal(plan.steps[1].value, 250000);
  assert.deepEqual(plan.steps[4].precedentCells.sort(), ['B2', 'B3', 'B4']);

  assert.throws(
    () =>
      validateAndNormalizeLiveExecutionPlan({
        steps: [{ cell: 'BAD_CELL', operation: 'set_value', value: 1 }],
      }),
    /invalid cell coordinate/i,
  );

  assert.throws(
    () =>
      validateAndNormalizeLiveExecutionPlan({
        steps: [{ cell: 'B2', operation: 'set_formula', value: '=SUM(A1:A5' }],
      }),
    /invalid formula syntax/i,
  );
});

test('Live Auto-Solver: HumanPacedStepRunner emits announce->typing->commit cadence, supports pause/resume/speed/cancel, and computes Weighted GPA accurately', async () => {
  const slowTimings = computeLiveStepTimings(0.5, 10);
  const normalTimings = computeLiveStepTimings(1, 10);
  const fastTimings = computeLiveStepTimings(2, 10);
  const instantTimings = computeLiveStepTimings('instant', 10);

  assert.ok(slowTimings.announceMs > normalTimings.announceMs);
  assert.ok(normalTimings.announceMs > fastTimings.announceMs);
  assert.equal(instantTimings.announceMs, 0);
  assert.equal(instantTimings.perCharMs, 0);

  const gpaPlan = validateAndNormalizeLiveExecutionPlan({
    title: 'Weighted GPA Calculator',
    summary: 'Compute course quality points and overall weighted GPA.',
    finalAnswerCell: 'D6',
    finalAnswerSummary: 'Final Weighted GPA across 14 credits.',
    steps: [
      { id: 's1', stepNumber: 1, phase: 'setup', title: 'Course Header', explanation: 'Add Course header', cell: 'A1', operation: 'set_header', value: 'Course', precedentCells: [] },
      { id: 's2', stepNumber: 2, phase: 'setup', title: 'Credits Header', explanation: 'Add Credits header', cell: 'B1', operation: 'set_header', value: 'Credits', precedentCells: [] },
      { id: 's3', stepNumber: 3, phase: 'setup', title: 'Grade Header', explanation: 'Add Grade header', cell: 'C1', operation: 'set_header', value: 'Grade', precedentCells: [] },
      { id: 's4', stepNumber: 4, phase: 'setup', title: 'QP Header', explanation: 'Add Quality Points header', cell: 'D1', operation: 'set_header', value: 'QP', precedentCells: [] },
      { id: 's5', stepNumber: 5, phase: 'inputs', title: 'Calculus Credits', explanation: 'Enter 4 credits', cell: 'B2', operation: 'set_value', value: 4, precedentCells: [] },
      { id: 's6', stepNumber: 6, phase: 'inputs', title: 'Calculus Grade', explanation: 'Enter 3.7 GPA', cell: 'C2', operation: 'set_value', value: 3.7, precedentCells: [] },
      { id: 's7', stepNumber: 7, phase: 'inputs', title: 'Algorithms Credits', explanation: 'Enter 3 credits', cell: 'B3', operation: 'set_value', value: 3, precedentCells: [] },
      { id: 's8', stepNumber: 8, phase: 'inputs', title: 'Algorithms Grade', explanation: 'Enter 4.0 GPA', cell: 'C3', operation: 'set_value', value: 4.0, precedentCells: [] },
      { id: 's9', stepNumber: 9, phase: 'intermediate_calc', title: 'Calc QP', explanation: 'Multiply credits * grade', cell: 'D2', operation: 'set_formula', value: '=B2*C2', precedentCells: ['B2', 'C2'] },
      { id: 's10', stepNumber: 10, phase: 'intermediate_calc', title: 'Algo QP', explanation: 'Multiply credits * grade', cell: 'D3', operation: 'set_formula', value: '=B3*C3', precedentCells: ['B3', 'C3'] },
      { id: 's11', stepNumber: 11, phase: 'final_formula', title: 'Weighted GPA', explanation: 'Divide total QP by total credits', cell: 'D6', operation: 'set_formula', value: '=SUM(D2:D3)/SUM(B2:B3)', precedentCells: ['D2:D3', 'B2:B3'] },
      { id: 's12', stepNumber: 12, phase: 'summary', title: 'Highlight GPA', explanation: 'Highlight final answer cell', cell: 'D6', operation: 'highlight_answer', value: 'Final Weighted GPA', precedentCells: ['D6'] },
    ],
  });

  const phasesObserved: string[] = [];
  const typingPreviews: string[] = [];
  let callbackCount = 0;

  const runner = new HumanPacedStepRunner({
    plan: gpaPlan,
    speed: 2,
    baseTimings: { announceMs: 12, charMs: 4, maxTypeMs: 25, commitMs: 8 },
    onUpdate: (snap) => {
      callbackCount += 1;
      phasesObserved.push(snap.subPhase);
      if (snap.aiTypingText) typingPreviews.push(snap.aiTypingText);
    },
  });

  // Start playing and pause shortly after first few emissions
  const playPromise = runner.play();
  await new Promise((r) => setTimeout(r, 35));
  runner.pause();
  await playPromise;

  assert.ok(callbackCount > 0);
  assert.equal(runner.getSnapshot().status, 'paused');
  assert.ok(phasesObserved.includes('announcing'));
  assert.ok(phasesObserved.includes('typing'));
  assert.ok(typingPreviews.length > 0);

  // Step forward one step manually while paused
  const indexBeforeStep = runner.getSnapshot().currentStepIndex;
  runner.stepForward();
  assert.equal(runner.getSnapshot().currentStepIndex, indexBeforeStep + 1);

  // Switch to instant and resume to completion
  runner.setSpeed('instant');
  await runner.resume();
  const completedSnap = runner.getSnapshot();
  assert.equal(completedSnap.status, 'completed');
  assert.equal(completedSnap.aiAnswerCell, 'D6');

  // Verify final GPA calculation via HyperFormula: (4*3.7 + 3*4.0) / 7 = 26.8 / 7 = 3.828571...
  const evalRes = evaluateWorkbook(completedSnap.workbook.sheets);
  const gpaVal = evalRes.sheets.LiveSolver?.computedRows?.[5]?.[3];
  assert.equal(typeof gpaVal, 'number');
  assert.ok(Math.abs(Number(gpaVal) - 26.8 / 7) < 1e-6);

  // Restart resets cleanly and destroy prevents dangling callbacks
  runner.restart();
  assert.equal(runner.getSnapshot().status, 'idle');
  assert.equal(runner.getSnapshot().currentStepIndex, 0);
  runner.destroy();
});

test('Live Auto-Solver: parses markdown-fenced JSON, key aliases (actions/plan), tolerant step coercion, and guards empty steps', () => {
  // 1. Markdown fences + prose wrapper + "actions" key + targetCell / operation aliases / missing '=' on formula / missing metadata
  const fencedResponse = [
    'Here is your spreadsheet execution plan:',
    '```json',
    JSON.stringify({
      title: 'Markdown Fenced Logistics Cost Plan',
      finalAnswerCell: 'LiveSolver!$B$4',
      actions: [
        { targetCell: 'Sheet1!A1', operation: 'write_text', value: 'Cost' },
        { ref: '$B$2', operation: 'write_value', value: '1,250' },
        { cellRef: 'b3', operation: 'number', value: '750' },
        { targetCell: 'B4', operation: 'write_formula', value: 'SUM(B2:B3)' },
      ],
    }),
    '```',
    'Let me know if you want changes.',
  ].join('\n');

  const parsedFromActions = validateAndNormalizeLiveExecutionPlan(fencedResponse);
  assert.equal(parsedFromActions.steps.length, 4);
  assert.equal(parsedFromActions.finalAnswerCell, 'B4');

  assert.equal(parsedFromActions.steps[0].cell, 'A1');
  assert.equal(parsedFromActions.steps[0].operation, 'set_header');
  assert.equal(parsedFromActions.steps[0].phase, 'setup');
  assert.ok(parsedFromActions.steps[0].title.length > 0);
  assert.ok(parsedFromActions.steps[0].explanation.length > 0);

  assert.equal(parsedFromActions.steps[1].cell, 'B2');
  assert.equal(parsedFromActions.steps[1].operation, 'set_value');
  assert.equal(parsedFromActions.steps[1].value, 1250);

  assert.equal(parsedFromActions.steps[2].cell, 'B3');
  assert.equal(parsedFromActions.steps[2].value, 750);

  assert.equal(parsedFromActions.steps[3].cell, 'B4');
  assert.equal(parsedFromActions.steps[3].operation, 'set_formula');
  assert.equal(parsedFromActions.steps[3].value, '=SUM(B2:B3)');
  assert.deepEqual(parsedFromActions.steps[3].precedentCells, ['B2', 'B3']);

  // 2. Alternative "plan" key + "formula" field alias + top-level array
  const parsedFromPlanKey = validateAndNormalizeLiveExecutionPlan({
    plan: [
      { cell: 'A1', operation: 'header', value: 'Metric' },
      { cell: 'B1', operation: 'formula', formula: 'AVERAGE(10, 20)' },
    ],
  });
  assert.equal(parsedFromPlanKey.steps.length, 2);
  assert.equal(parsedFromPlanKey.steps[1].operation, 'set_formula');
  assert.equal(parsedFromPlanKey.steps[1].value, '=AVERAGE(10, 20)');

  const parsedFromTopArray = validateAndNormalizeLiveExecutionPlan([
    { cell: 'C1', operation: 'text', value: 'Total' },
  ]);
  assert.equal(parsedFromTopArray.steps.length, 1);
  assert.equal(parsedFromTopArray.steps[0].operation, 'set_header');

  // 3. Actionable error diagnostics & HumanPacedStepRunner empty-plan guard
  assert.throws(
    () => validateAndNormalizeLiveExecutionPlan({}),
    /empty json payload/i,
  );
  assert.throws(
    () => validateAndNormalizeLiveExecutionPlan({ title: 'Empty', steps: [] }),
    /at least one atomic step/i,
  );
  assert.throws(
    () =>
      new HumanPacedStepRunner({
        plan: {
          title: 'Empty',
          summary: '',
          finalAnswerCell: 'A1',
          finalAnswerSummary: '',
          steps: [],
        },
        onUpdate: () => undefined,
      }),
    /at least one atomic step/i,
  );
});

test('Live Auto-Solver: extracts data.candidateSteps and nested data.plan.steps while preserving outer metadata', () => {
  const fromCandidateSteps = validateAndNormalizeLiveExecutionPlan({
    title: 'Candidate Steps Plan',
    finalAnswerCell: 'B2',
    candidateSteps: [
      { cell: 'A1', operation: 'set_header', value: 'Revenue' },
      { cell: 'B1', operation: 'set_value', value: '500' },
      { cell: 'B2', operation: 'set_formula', value: '=B1*2' },
    ],
  });
  assert.equal(fromCandidateSteps.title, 'Candidate Steps Plan');
  assert.equal(fromCandidateSteps.finalAnswerCell, 'B2');
  assert.equal(fromCandidateSteps.steps.length, 3);
  assert.deepEqual(fromCandidateSteps.steps[2].precedentCells, ['B1']);

  const fromNestedPlan = validateAndNormalizeLiveExecutionPlan({
    title: 'Outer Plan Title',
    finalAnswerCell: 'C3',
    plan: {
      steps: [
        { cell: 'A1', operation: 'set_header', value: 'Qty' },
        { cell: 'B1', operation: 'set_header', value: 'Price' },
        { cell: 'C3', operation: 'set_formula', value: '=A2*B2' },
      ],
    },
  });
  assert.equal(fromNestedPlan.title, 'Outer Plan Title');
  assert.equal(fromNestedPlan.finalAnswerCell, 'C3');
  assert.equal(fromNestedPlan.steps.length, 3);
  assert.equal(fromNestedPlan.steps[2].cell, 'C3');
});

test('Live Auto-Solver: generateLivePlanWithRetry retries once on empty steps or 422 JSON parse failure and throws 422 with rawSnippet when exhausted', async () => {
  const MOCK_USAGE = {
    promptTokens: 10,
    outputTokens: 20,
    totalTokens: 30,
    model: 'gemini-3.1-flash-lite',
    provider: 'gemini' as const,
  };
  const promptsSeen: string[] = [];
  let callIndex = 0;

  // Case 1: Attempt 1 returns 0 candidate steps, Attempt 2 returns wrapped candidateSteps inside markdown/object
  const recovered = await generateLivePlanWithRetry({
    question: 'Calculate profit from 100 revenue and 60 cost.',
    invokeModel: async (req) => {
      promptsSeen.push(req.prompt);
      callIndex += 1;
      if (callIndex === 1) {
        return {
          data: { title: 'Empty', steps: [] },
          rawText: '{"title":"Empty","steps":[]}',
          usage: MOCK_USAGE,
        };
      }
      return {
        data: {
          title: 'Profit Model',
          finalAnswerCell: 'B3',
          candidateSteps: [
            { cell: 'B1', operation: 'set_value', value: 100 },
            { cell: 'B2', operation: 'set_value', value: 60 },
            { cell: 'B3', operation: 'set_formula', value: 'B1-B2' },
          ],
        },
        rawText: '{"title":"Profit Model","candidateSteps":[...]}',
        usage: MOCK_USAGE,
      };
    },
  });

  assert.equal(recovered.attempts, 2);
  assert.equal(recovered.plan.steps.length, 3);
  assert.equal(recovered.plan.steps[2].value, '=B1-B2');
  assert.match(promptsSeen[1], /CORRECTION REQUIRED/i);
  assert.match(promptsSeen[1], /non-empty "steps"/i);

  // Case 2: Attempt 1 throws 422 AIProviderError (malformed JSON), Attempt 2 succeeds
  const promptsCase2: string[] = [];
  let callIndex2 = 0;
  const recoveredFrom422 = await generateLivePlanWithRetry({
    question: 'Sum 10 and 20.',
    invokeModel: async (req) => {
      promptsCase2.push(req.prompt);
      callIndex2 += 1;
      if (callIndex2 === 1) {
        throw new AIProviderError('Unparseable JSON from model', 422, true, 'Here is my prose without json...');
      }
      return {
        data: {
          plan: {
            steps: [{ cell: 'A1', operation: 'set_formula', value: '=10+20' }],
          },
        },
        rawText: '{"plan":{"steps":[{"cell":"A1","operation":"set_formula","value":"=10+20"}]}}',
        usage: MOCK_USAGE,
      };
    },
  });

  assert.equal(recoveredFrom422.attempts, 2);
  assert.equal(recoveredFrom422.plan.steps.length, 1);
  assert.match(promptsCase2[1], /CORRECTION REQUIRED/i);

  // Case 3: Both attempts return 0 candidate steps -> rejects with AIProviderError 422 & rawSnippet
  await assert.rejects(
    () =>
      generateLivePlanWithRetry({
        question: 'Impossible prompt',
        invokeModel: async () => ({
          data: {},
          rawText: '{"unexpected":"empty_payload_sample"}',
          usage: MOCK_USAGE,
        }),
      }),
    (err: unknown) => {
      assert.ok(err instanceof AIProviderError);
      assert.equal(err.statusCode, 422);
      assert.match(err.message, /empty json payload|at least one atomic step/i);
      assert.ok(err.rawSnippet && err.rawSnippet.includes('empty_payload_sample'));
      return true;
    },
  );
});



