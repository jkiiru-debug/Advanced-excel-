import type {
  CellValue,
  ExecutedCellRecord,
  ExecutionLogEntry,
  PlannedCellOperation,
  SheetData,
  StepVerificationStatus,
  WorkbookModel,
} from '../types/excel';
import { verifyFormulaIndependently } from '../utils/formulaEngine';
import { createEmptySheet } from '../utils/workbook';

export interface ExecuteOperationResult {
  nextWorkbook: WorkbookModel;
  record: ExecutedCellRecord;
  log: ExecutionLogEntry;
}

function ensureSheetDimensions(sheet: SheetData, targetRow: number, targetCol: number): CellValue[][] {
  const currentCols = Math.max(sheet.rows[0]?.length || 10, targetCol + 1);
  const nextRows = sheet.rows.map((r) => {
    if (r.length >= currentCols) return [...r];
    return [...r, ...Array(currentCols - r.length).fill(null)];
  });
  while (nextRows.length <= targetRow) {
    nextRows.push(Array(currentCols).fill(null));
  }
  return nextRows;
}

function recoverFormulaFormatting(formula: string): string {
  let cleaned = formula.trim();
  while (cleaned.startsWith('==')) {
    cleaned = cleaned.slice(1);
  }
  if (!cleaned.startsWith('=')) {
    cleaned = `=${cleaned}`;
  }
  return cleaned;
}

export function executeCellOperation(
  workbook: WorkbookModel,
  op: PlannedCellOperation | ExecutedCellRecord,
): ExecuteOperationResult {
  const started = Date.now();
  const nowIso = new Date().toISOString();

  if (op.operationType === 'create-sheet') {
    const existing = workbook.sheets.find((s) => s.name === op.sheetName);
    let nextSheets = workbook.sheets;
    if (!existing) {
      const created = createEmptySheet(op.sheetName, 24, 10);
      nextSheets = [...workbook.sheets, created];
    }

    const nextWorkbook: WorkbookModel = {
      ...workbook,
      activeSheet: op.sheetName,
      sheets: nextSheets,
      updatedAt: nowIso,
    };

    const durationMs = Math.max(1, Date.now() - started);
    const record: ExecutedCellRecord = {
      ...op,
      previousValue: null,
      actualOutput: op.sheetName,
      verificationStatus: 'data-entered',
      status: 'completed',
      executedAt: nowIso,
      durationMs,
      crossCheckNote: `Worksheet "${op.sheetName}" created and focused.`,
    };

    const log: ExecutionLogEntry = {
      id: `step_log_${Date.now()}_${op.sequence}`,
      timestamp: new Date().toLocaleTimeString(),
      level: 'info',
      sheetName: op.sheetName,
      cellRef: op.cellRef,
      message: `Step ${op.sequence}: Activated worksheet "${op.sheetName}"`,
      computedValue: op.sheetName,
      durationMs,
    };

    return { nextWorkbook, record, log };
  }

  let targetSheet = workbook.sheets.find((s) => s.name === op.sheetName);
  let baseSheets = workbook.sheets;
  if (!targetSheet) {
    targetSheet = createEmptySheet(op.sheetName, Math.max(24, op.row + 4), Math.max(10, op.col + 3));
    baseSheets = [...workbook.sheets, targetSheet];
  }

  const previousValue = targetSheet.rows[op.row]?.[op.col] ?? null;
  const nextRows = ensureSheetDimensions(targetSheet, op.row, op.col);

  const isFormulaOp =
    op.operationType === 'enter-formula' ||
    Boolean(op.formula) ||
    (typeof op.value === 'string' && op.value.trim().startsWith('='));

  let writtenFormula = isFormulaOp ? recoverFormulaFormatting(String(op.formula || op.value || '')) : undefined;
  const writtenValue: CellValue = isFormulaOp ? (writtenFormula as string) : op.value;

  if (op.operationType !== 'apply-format' && op.operationType !== 'verify-cell') {
    nextRows[op.row][op.col] = writtenValue;
  }

  const nextCellStyles = { ...targetSheet.cellStyles };
  if (op.formatStyle) {
    nextCellStyles[op.cellRef] = {
      ...(nextCellStyles[op.cellRef] || {}),
      ...op.formatStyle,
    };
  }

  const updatedSheet: SheetData = {
    ...targetSheet,
    rows: nextRows,
    cellStyles: nextCellStyles,
  };

  const nextSheets = baseSheets.map((s) => (s.name === op.sheetName ? updatedSheet : s));
  const nextWorkbook: WorkbookModel = {
    ...workbook,
    activeSheet: op.sheetName,
    sheets: nextSheets,
    updatedAt: nowIso,
  };

  let actualOutput: CellValue = nextRows[op.row][op.col];
  let verificationStatus: StepVerificationStatus = 'data-entered';
  let status: ExecutedCellRecord['status'] = 'completed';
  let errorMessage: string | undefined;
  let crossCheckNote: string | undefined;

  if (isFormulaOp && writtenFormula) {
    let verification = verifyFormulaIndependently(
      writtenFormula,
      nextSheets,
      op.sheetName,
      op.row,
      op.col,
    );

    if (verification.verificationStatus === 'failed' && writtenFormula !== String(op.formula || op.value)) {
      writtenFormula = recoverFormulaFormatting(writtenFormula);
      nextRows[op.row][op.col] = writtenFormula;
      verification = verifyFormulaIndependently(
        writtenFormula,
        nextSheets,
        op.sheetName,
        op.row,
        op.col,
      );
    }

    verificationStatus = verification.verificationStatus;
    actualOutput = verification.actualOutput;
    errorMessage = verification.errorMessage;
    crossCheckNote = verification.crossCheckNote;

    if (verification.verificationStatus === 'failed') {
      status = 'failed';
    }
  } else {
    crossCheckNote = `Written directly to ${op.sheetName}!${op.cellRef}.`;
  }

  const durationMs = Math.max(1, Date.now() - started);
  const record: ExecutedCellRecord = {
    ...op,
    formula: writtenFormula ?? op.formula,
    previousValue,
    actualOutput,
    verificationStatus,
    status,
    errorMessage,
    executedAt: nowIso,
    durationMs,
    crossCheckNote,
  };

  const log: ExecutionLogEntry = {
    id: `step_log_${Date.now()}_${op.sequence}`,
    timestamp: new Date().toLocaleTimeString(),
    level: status === 'failed' ? 'error' : isFormulaOp ? 'success' : 'info',
    sheetName: op.sheetName,
    cellRef: op.cellRef,
    message:
      status === 'failed'
        ? `Step ${op.sequence} [${op.sheetName}!${op.cellRef}] Error: ${errorMessage || 'Calculation failed'}`
        : `Step ${op.sequence} [${op.sheetName}!${op.cellRef}]: ${op.simpleExplanation}`,
    formula: writtenFormula,
    computedValue: actualOutput !== null && actualOutput !== undefined ? String(actualOutput) : undefined,
    durationMs,
  };

  return { nextWorkbook, record, log };
}

export function revertCellOperation(
  workbook: WorkbookModel,
  record: ExecutedCellRecord,
): { nextWorkbook: WorkbookModel; revertedRecord: ExecutedCellRecord } {
  const nowIso = new Date().toISOString();

  if (record.operationType === 'create-sheet') {
    const revertedRecord: ExecutedCellRecord = {
      ...record,
      status: 'pending',
      actualOutput: null,
      executedAt: undefined,
    };
    return { nextWorkbook: workbook, revertedRecord };
  }

  const nextSheets = workbook.sheets.map((s) => {
    if (s.name !== record.sheetName) return s;
    const nextRows = s.rows.map((r) => [...r]);
    if (nextRows[record.row] && record.col < nextRows[record.row].length) {
      nextRows[record.row][record.col] = record.previousValue ?? null;
    }
    const nextStyles = { ...s.cellStyles };
    if (record.previousValue === null || record.previousValue === undefined) {
      delete nextStyles[record.cellRef];
    }
    return { ...s, rows: nextRows, cellStyles: nextStyles };
  });

  return {
    nextWorkbook: {
      ...workbook,
      activeSheet: record.sheetName,
      sheets: nextSheets,
      updatedAt: nowIso,
    },
    revertedRecord: {
      ...record,
      status: 'pending',
      actualOutput: null,
      errorMessage: undefined,
      executedAt: undefined,
      verificationStatus: record.operationType === 'enter-formula' ? 'syntax-checked' : 'data-entered',
    },
  };
}
