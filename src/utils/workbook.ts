import * as XLSX from 'xlsx';
import type {
  CellStyle,
  CellValue,
  ExecutedCellRecord,
  QAAuditIssue,
  SheetData,
  WorkbookModel,
} from '../types/excel';
import { cellCoordsToRef, evaluateWorkbook } from './formulaEngine';

export function formatCellDisplay(
  value: CellValue,
  style?: CellStyle,
): string {
  if (value === null || value === undefined || value === '') return '';
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';

  const fmt = style?.format || 'general';
  if (typeof value === 'number' && !Number.isNaN(value)) {
    const decimals = style?.decimals ?? (fmt === 'currency' || fmt === 'percent' ? 2 : undefined);
    if (fmt === 'currency') {
      const symbol = style?.currencySymbol || '$';
      return `${symbol}${value.toLocaleString(undefined, {
        minimumFractionDigits: decimals ?? 2,
        maximumFractionDigits: decimals ?? 2,
      })}`;
    }
    if (fmt === 'percent') {
      return `${(value * 100).toLocaleString(undefined, {
        minimumFractionDigits: decimals ?? 1,
        maximumFractionDigits: decimals ?? 1,
      })}%`;
    }
    if (fmt === 'number') {
      return value.toLocaleString(undefined, {
        minimumFractionDigits: decimals ?? 0,
        maximumFractionDigits: decimals ?? 2,
      });
    }
    return Number.isInteger(value)
      ? value.toLocaleString()
      : value.toLocaleString(undefined, { maximumFractionDigits: 4 });
  }

  return String(value);
}

// Protect against CSV Formula Injection (CWE-1236)
export function sanitizeCsvCell(val: CellValue): string {
  if (val === null || val === undefined) return '';
  const str = String(val);
  const dangerousStart = /^[=+\-@\t\r]/;
  const safe = dangerousStart.test(str) ? `'${str}` : str;
  if (safe.includes(',') || safe.includes('"') || safe.includes('\n')) {
    return `"${safe.replace(/"/g, '""')}"`;
  }
  return safe;
}

export function createEmptySheet(name = 'Sheet1', rowCount = 30, colCount = 12): SheetData {
  const rows: CellValue[][] = Array.from({ length: rowCount }, () =>
    Array.from({ length: colCount }, () => null),
  );
  return {
    id: `sheet_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
    name,
    rows,
    colWidths: {},
    rowHeights: {},
    cellStyles: {},
    frozenRows: 1,
    frozenCols: 0,
  };
}

export function normalizeSheetGrid(sheet: SheetData, minRows = 25, minCols = 10): SheetData {
  const maxRowCols = sheet.rows.reduce((max, r) => Math.max(max, r.length), 0);
  const targetCols = Math.max(minCols, maxRowCols);
  const targetRows = Math.max(minRows, sheet.rows.length);

  const normalizedRows: CellValue[][] = Array.from({ length: targetRows }, (_, r) => {
    const existingRow = sheet.rows[r] || [];
    return Array.from({ length: targetCols }, (_, c) => {
      const val = existingRow[c];
      return val === undefined ? null : val;
    });
  });

  return {
    ...sheet,
    rows: normalizedRows,
  };
}

export const MAX_IMPORT_SHEETS = 25;
export const MAX_IMPORT_ROWS = 5000;
export const MAX_IMPORT_COLS = 100;

const UNSAFE_OBJECT_KEYS = new Set(['__proto__', 'constructor', 'prototype']);

function sanitizeSheetName(raw: string, fallbackIndex: number): string {
  const cleaned = String(raw || '').replace(/[\u0000-\u001f]/g, '').trim().slice(0, 100);
  if (!cleaned || UNSAFE_OBJECT_KEYS.has(cleaned)) {
    return `Sheet${fallbackIndex}`;
  }
  return cleaned;
}

export function sanitizeWorkbookModel(raw: unknown): WorkbookModel | null {
  if (!raw || typeof raw !== 'object') return null;
  const candidate = raw as Record<string, unknown>;
  if (typeof candidate.id !== 'string' || !candidate.id.trim()) return null;
  if (typeof candidate.name !== 'string' || !candidate.name.trim()) return null;

  const rawSheets = Array.isArray(candidate.sheets) ? candidate.sheets : [];
  const validSheets: SheetData[] = [];
  for (let i = 0; i < rawSheets.length && validSheets.length < 50; i++) {
    const s = rawSheets[i] as Record<string, unknown> | null;
    if (!s || typeof s !== 'object') continue;
    const safeName = sanitizeSheetName(typeof s.name === 'string' ? s.name : '', validSheets.length + 1);
    const rawRows = Array.isArray(s.rows) ? s.rows : [];
    const rows: CellValue[][] =
      rawRows.length > 0
        ? rawRows.slice(0, MAX_IMPORT_ROWS).map((r) =>
            Array.isArray(r)
              ? r.slice(0, MAX_IMPORT_COLS).map((c) =>
                  c === undefined || (typeof c === 'object' && c !== null) ? null : (c as CellValue),
                )
              : [null],
          )
        : createEmptySheet(safeName).rows;

    validSheets.push({
      id: typeof s.id === 'string' && s.id.trim() ? s.id : `sheet_${validSheets.length + 1}`,
      name: safeName,
      rows,
      colWidths:
        s.colWidths && typeof s.colWidths === 'object' && !Array.isArray(s.colWidths)
          ? (s.colWidths as Record<number, number>)
          : {},
      rowHeights:
        s.rowHeights && typeof s.rowHeights === 'object' && !Array.isArray(s.rowHeights)
          ? (s.rowHeights as Record<number, number>)
          : {},
      cellStyles:
        s.cellStyles && typeof s.cellStyles === 'object' && !Array.isArray(s.cellStyles)
          ? (s.cellStyles as Record<string, CellStyle>)
          : {},
      frozenRows: typeof s.frozenRows === 'number' && Number.isFinite(s.frozenRows) ? Math.max(0, s.frozenRows) : 1,
      frozenCols: typeof s.frozenCols === 'number' && Number.isFinite(s.frozenCols) ? Math.max(0, s.frozenCols) : 0,
      protected: Boolean(s.protected),
    });
  }

  if (validSheets.length === 0) {
    validSheets.push(createEmptySheet('Sheet1'));
  }

  const rawActiveSheet = typeof candidate.activeSheet === 'string' ? candidate.activeSheet : '';
  const activeSheet = validSheets.some((s) => s.name === rawActiveSheet)
    ? rawActiveSheet
    : validSheets[0].name;

  const now = new Date().toISOString();
  return {
    id: candidate.id.trim(),
    name: candidate.name.trim(),
    folder: typeof candidate.folder === 'string' && candidate.folder.trim() ? candidate.folder : 'General',
    description: typeof candidate.description === 'string' ? candidate.description : '',
    workspaceId: typeof candidate.workspaceId === 'string' && candidate.workspaceId.trim() ? candidate.workspaceId : 'ws_personal',
    ownerId: typeof candidate.ownerId === 'string' && candidate.ownerId.trim() ? candidate.ownerId : 'local_user',
    activeSheet,
    sheets: validSheets,
    editorIds: Array.isArray(candidate.editorIds) ? candidate.editorIds.filter((x): x is string => typeof x === 'string') : [],
    viewerIds: Array.isArray(candidate.viewerIds) ? candidate.viewerIds.filter((x): x is string => typeof x === 'string') : [],
    versionCount: typeof candidate.versionCount === 'number' && Number.isFinite(candidate.versionCount) ? candidate.versionCount : 1,
    createdAt: typeof candidate.createdAt === 'string' ? candidate.createdAt : now,
    updatedAt: typeof candidate.updatedAt === 'string' ? candidate.updatedAt : now,
  };
}

export function parseWorkbookFile(fileName: string, buffer: ArrayBuffer): WorkbookModel {
  let wb: XLSX.WorkBook;
  try {
    wb = XLSX.read(buffer, { type: 'array', cellFormula: true, cellStyles: true });
  } catch (err) {
    throw new Error(
      `Could not parse spreadsheet "${fileName}": ${err instanceof Error ? err.message : 'Invalid file format'}`,
    );
  }

  const sheets: SheetData[] = [];
  const sheetNames = Array.isArray(wb.SheetNames) ? wb.SheetNames.slice(0, MAX_IMPORT_SHEETS) : [];

  for (const rawSheetName of sheetNames) {
    if (!rawSheetName || UNSAFE_OBJECT_KEYS.has(rawSheetName)) continue;
    const ws = Object.prototype.hasOwnProperty.call(wb.Sheets || {}, rawSheetName)
      ? wb.Sheets[rawSheetName]
      : undefined;
    if (!ws) continue;

    const range = XLSX.utils.decode_range(typeof ws['!ref'] === 'string' ? ws['!ref'] : 'A1:A1');
    const rowCount = Math.min(Math.max((Number.isFinite(range.e.r) ? range.e.r : 0) + 1, 1), MAX_IMPORT_ROWS);
    const colCount = Math.min(Math.max((Number.isFinite(range.e.c) ? range.e.c : 0) + 1, 1), MAX_IMPORT_COLS);

    const rows: CellValue[][] = Array.from({ length: rowCount }, () =>
      Array.from({ length: colCount }, () => null),
    );
    const cellStyles: Record<string, CellStyle> = {};

    for (let r = 0; r < rowCount; r++) {
      for (let c = 0; c < colCount; c++) {
        const addr = XLSX.utils.encode_cell({ r, c });
        const cell = Object.prototype.hasOwnProperty.call(ws, addr) ? ws[addr] : undefined;
        if (!cell) continue;
        if (cell.f) {
          rows[r][c] = `=${cell.f}`;
        } else if (cell.v !== undefined) {
          rows[r][c] = cell.v as CellValue;
        }
        if (cell.z && typeof cell.z === 'string') {
          if (cell.z.includes('$')) {
            cellStyles[cellCoordsToRef(r, c)] = { format: 'currency' };
          } else if (cell.z.includes('%')) {
            cellStyles[cellCoordsToRef(r, c)] = { format: 'percent' };
          }
        }
      }
    }

    const colWidths: Record<number, number> = {};
    if (Array.isArray(ws['!cols'])) {
      ws['!cols'].slice(0, MAX_IMPORT_COLS).forEach((colInfo, idx) => {
        if (colInfo?.wpx) colWidths[idx] = Math.max(70, Math.min(360, colInfo.wpx));
        else if (colInfo?.wch) colWidths[idx] = Math.max(70, Math.min(360, colInfo.wch * 8));
      });
    }

    const safeName = sanitizeSheetName(rawSheetName, sheets.length + 1);
    sheets.push({
      id: `sheet_${sheets.length + 1}_${safeName.replace(/[^a-zA-Z0-9]/g, '_')}`,
      name: safeName,
      rows,
      colWidths,
      rowHeights: {},
      cellStyles,
      frozenRows: 1,
      frozenCols: 0,
    });
  }

  if (sheets.length === 0) {
    sheets.push(createEmptySheet('Sheet1'));
  }

  const cleanName = fileName.replace(/\.(xlsx|xls|csv)$/i, '') || 'Imported Workbook';
  const now = new Date().toISOString();
  return {
    id: `wb_${Date.now()}`,
    name: cleanName,
    folder: 'Imported',
    description: `Imported from ${fileName}`,
    workspaceId: 'ws_personal',
    ownerId: 'local_user',
    activeSheet: sheets[0].name,
    sheets,
    editorIds: [],
    viewerIds: [],
    versionCount: 1,
    createdAt: now,
    updatedAt: now,
  };
}

export function exportWorkbookToXlsx(
  workbook: WorkbookModel,
  options?: { includeQaAudit?: QAAuditIssue[]; stepAuditTrail?: ExecutedCellRecord[]; fileName?: string },
): void {
  const outWb = XLSX.utils.book_new();
  const evalResult = evaluateWorkbook(workbook.sheets);

  for (const sheet of workbook.sheets) {
    // Trim trailing completely empty rows/cols so exported xlsx is clean while preserving ALL data rows (no 120-row cap)
    let maxR = 0;
    let maxC = 0;
    for (let r = 0; r < sheet.rows.length; r++) {
      const row = sheet.rows[r] || [];
      for (let c = 0; c < row.length; c++) {
        if (row[c] !== null && row[c] !== undefined && row[c] !== '') {
          if (r > maxR) maxR = r;
          if (c > maxC) maxC = c;
        }
      }
    }

    const ws: XLSX.WorkSheet = {};
    const computedSheet = evalResult.sheets[sheet.name];

    for (let r = 0; r <= maxR; r++) {
      const row = sheet.rows[r] || [];
      for (let c = 0; c <= maxC; c++) {
        const val = row[c];
        if (val === null || val === undefined || val === '') continue;
        const addr = XLSX.utils.encode_cell({ r, c });
        const ref = cellCoordsToRef(r, c);
        const style = sheet.cellStyles[ref];

        if (typeof val === 'string' && val.startsWith('=')) {
          const cached = computedSheet?.computedRows?.[r]?.[c];
          const cellObj: XLSX.CellObject = {
            t: typeof cached === 'number' ? 'n' : typeof cached === 'boolean' ? 'b' : 's',
            f: val.slice(1),
            ...(cached !== null && cached !== undefined ? { v: cached as string | number | boolean } : {}),
          };
          ws[addr] = cellObj;
        } else if (typeof val === 'number') {
          ws[addr] = { t: 'n', v: val };
        } else if (typeof val === 'boolean') {
          ws[addr] = { t: 'b', v: val };
        } else {
          ws[addr] = { t: 's', v: String(val) };
        }

        if (style?.format === 'currency') {
          ws[addr].z = '$#,##0.00';
        } else if (style?.format === 'percent') {
          ws[addr].z = '0.00%';
        }
      }
    }

    ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: maxR, c: maxC } });
    ws['!cols'] = Array.from({ length: maxC + 1 }, (_, c) => ({
      wpx: sheet.colWidths[c] || 120,
    }));

    const safeSheetName = sheet.name.slice(0, 31).replace(/[\\/?*[\]:]/g, '_') || 'Sheet';
    XLSX.utils.book_append_sheet(outWb, ws, safeSheetName);
  }

  if (options?.includeQaAudit && options.includeQaAudit.length > 0) {
    const qaHeaders = [
      'Test ID',
      'Worksheet',
      'Cell Reference',
      'Formula',
      'Expected Result',
      'Actual Result',
      'Verification Status',
      'Error Description',
      'Suggested Correction',
    ];
    const qaRows = options.includeQaAudit.map((issue) => [
      issue.testId,
      issue.sheet,
      issue.cellRef,
      issue.formula,
      issue.expectedResult,
      issue.actualResult,
      issue.status,
      issue.errorDescription,
      issue.suggestedCorrection,
    ]);
    const qaWs = XLSX.utils.aoa_to_sheet([qaHeaders, ...qaRows]);
    qaWs['!cols'] = [
      { wch: 12 },
      { wch: 18 },
      { wch: 14 },
      { wch: 34 },
      { wch: 22 },
      { wch: 22 },
      { wch: 16 },
      { wch: 40 },
      { wch: 40 },
    ];
    XLSX.utils.book_append_sheet(outWb, qaWs, 'QA_Audit');
  }

  if (options?.stepAuditTrail && options.stepAuditTrail.length > 0) {
    const auditHeaders = [
      'Seq',
      'Worksheet',
      'Cell',
      'Operation',
      'Previous Value',
      'Entered Value / Formula',
      'Calculated Output',
      'Verification Status',
      'Explanation',
      'Timestamp',
    ];
    const auditRows = options.stepAuditTrail.map((rec) => [
      rec.sequence,
      rec.sheetName,
      rec.cellRef,
      rec.operationType,
      rec.previousValue ?? '',
      rec.formula || rec.value || '',
      rec.actualOutput ?? '',
      rec.verificationStatus,
      rec.simpleExplanation,
      rec.executedAt || '',
    ]);
    const auditWs = XLSX.utils.aoa_to_sheet([auditHeaders, ...auditRows]);
    auditWs['!cols'] = [
      { wch: 8 },
      { wch: 16 },
      { wch: 10 },
      { wch: 16 },
      { wch: 18 },
      { wch: 30 },
      { wch: 20 },
      { wch: 20 },
      { wch: 48 },
      { wch: 24 },
    ];
    XLSX.utils.book_append_sheet(outWb, auditWs, 'Execution_Audit_Trail');
  }

  const fileName = options?.fileName || `${workbook.name.replace(/[^a-zA-Z0-9_-]/g, '_')}.xlsx`;
  XLSX.writeFile(outWb, fileName);
}

export function exportSheetToSafeCsv(sheet: SheetData, fileName?: string): void {
  const lines = sheet.rows
    .filter((row) => row.some((c) => c !== null && c !== undefined && c !== ''))
    .map((row) => row.map((cell) => sanitizeCsvCell(cell)).join(','));

  const blob = new Blob([lines.join('\n')], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = fileName || `${sheet.name.replace(/[^a-zA-Z0-9_-]/g, '_')}.csv`;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  URL.revokeObjectURL(url);
}
