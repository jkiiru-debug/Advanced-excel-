import type { ExecutedCellRecord, StepExecutionPlan, WorkbookModel } from '../types/excel';
import { exportWorkbookToXlsx, sanitizeCsvCell } from '../utils/workbook';

export interface ExecutionAuditSummary {
  total: number;
  completed: number;
  pending: number;
  failed: number;
  formulaCount: number;
  verifiedFormulaCount: number;
  nativeExcelCount: number;
  progressPercent: number;
}

export function summarizeExecutionSession(records: ExecutedCellRecord[]): ExecutionAuditSummary {
  const total = records.length;
  let completed = 0;
  let pending = 0;
  let failed = 0;
  let formulaCount = 0;
  let verifiedFormulaCount = 0;
  let nativeExcelCount = 0;

  for (const r of records) {
    if (r.status === 'completed') completed += 1;
    else if (r.status === 'failed') failed += 1;
    else pending += 1;

    if (r.operationType === 'enter-formula' || r.formula) {
      formulaCount += 1;
      if (r.status === 'completed' && r.verificationStatus === 'verified-engine') {
        verifiedFormulaCount += 1;
      } else if (r.status === 'completed' && r.verificationStatus === 'native-excel-required') {
        nativeExcelCount += 1;
      }
    }
  }

  const executed = completed + failed;
  const progressPercent = total > 0 ? Math.round((executed / total) * 100) : 0;

  return {
    total,
    completed,
    pending,
    failed,
    formulaCount,
    verifiedFormulaCount,
    nativeExcelCount,
    progressPercent,
  };
}

export function exportStepAuditToXlsx(
  workbook: WorkbookModel,
  records: ExecutedCellRecord[],
  fileName?: string,
): void {
  exportWorkbookToXlsx(workbook, {
    stepAuditTrail: records,
    fileName,
  });
}

export function buildStepAuditCsvContent(plan: StepExecutionPlan, records: ExecutedCellRecord[]): string {
  const headers = [
    'Seq',
    'Worksheet',
    'Cell',
    'Operation',
    'Status',
    'Value / Formula',
    'Calculated Output',
    'Verification',
    'Explanation',
    'Timestamp',
  ];

  const rows = records.map((r) => [
    r.sequence,
    r.sheetName,
    r.cellRef,
    r.operationType,
    r.status,
    r.formula || r.value || '',
    r.actualOutput ?? '',
    r.verificationStatus,
    r.simpleExplanation,
    r.executedAt || '',
  ]);

  const metaLines = [
    [sanitizeCsvCell('Question'), sanitizeCsvCell(plan.question)].join(','),
    [sanitizeCsvCell('Task Summary'), sanitizeCsvCell(plan.interpretation.taskSummary)].join(','),
    '',
  ];

  const csvLines = [
    ...metaLines,
    headers.map((h) => sanitizeCsvCell(h)).join(','),
    ...rows.map((row) => row.map((cell) => sanitizeCsvCell(cell)).join(',')),
  ];

  return csvLines.join('\n');
}

export function exportStepAuditToCsv(plan: StepExecutionPlan, records: ExecutedCellRecord[]): void {
  const content = buildStepAuditCsvContent(plan, records);
  const blob = new Blob([content], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = `${plan.workbookName.replace(/[^a-zA-Z0-9_-]/g, '_') || 'step_audit'}_working_out.csv`;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  URL.revokeObjectURL(url);
}
