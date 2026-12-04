import test from 'node:test';
import assert from 'node:assert/strict';
import * as XLSX from 'xlsx';
import {
  cellCoordsToRef,
  evaluateSingleFormulaWithContext,
  evaluateWorkbook,
  extractCellDependencies,
  runWorkbookQAAudit,
  validateFormulaSyntax,
} from '../src/utils/formulaEngine.ts';
import {
  MAX_IMPORT_COLS,
  MAX_IMPORT_ROWS,
  parseWorkbookFile,
  sanitizeCsvCell,
  sanitizeWorkbookModel,
} from '../src/utils/workbook.ts';
import { previewDataPrep } from '../src/utils/dataPrep.ts';
import { analyzeSheet, buildChartSeries } from '../src/utils/analytics.ts';
import { getQuestionByIndex, TOTAL_10K_QUESTIONS } from '../src/data/questionBank10k.ts';
import type { SheetData } from '../src/types/excel.ts';

test('Formula Engine: HyperFormula evaluates arithmetic and aggregate formulas', () => {
  const sheet: SheetData = {
    id: 's1',
    name: 'Revenue',
    rows: [
      ['Item', 'Qty', 'Price', 'Total'],
      ['Widget A', 10, 25, '=B2*C2'],
      ['Widget B', 5, 40, '=B3*C3'],
      ['Grand Total', '=SUM(B2:B3)', null, '=SUM(D2:D3)'],
    ],
    colWidths: {},
    rowHeights: {},
    cellStyles: {},
    frozenRows: 1,
    frozenCols: 0,
  };

  const evalRes = evaluateWorkbook([sheet]);
  assert.equal(evalRes.totalFormulas, 4);
  assert.equal(evalRes.verifiedCount, 4);
  assert.equal(evalRes.errorCount, 0);
  assert.equal(evalRes.sheets.Revenue.computedRows[1][3], 250);
  assert.equal(evalRes.sheets.Revenue.computedRows[2][3], 200);
  assert.equal(evalRes.sheets.Revenue.computedRows[3][1], 15);
  assert.equal(evalRes.sheets.Revenue.computedRows[3][3], 450);
});

test('Formula Engine: distinguishes Excel 365 formulas from engine errors', () => {
  const xlookupSupported = evaluateSingleFormulaWithContext(
    '=XLOOKUP("North", A2:A3, B2:B3)',
    ['Region', 'Sales'],
    [
      ['North', 1200],
      ['South', 950],
    ],
  );
  assert.equal(xlookupSupported.status, 'verified-engine');
  assert.equal(xlookupSupported.computedValue, 1200);

  const modernOnly = evaluateSingleFormulaWithContext(
    '=TEXTSPLIT("North,East", ",")',
    ['Region', 'Sales'],
    [['North', 1200]],
  );
  assert.equal(modernOnly.status, 'syntax-checked');

  const divZero = evaluateSingleFormulaWithContext('=10/0', ['A'], [[1]]);
  assert.equal(divZero.status, 'error');
  assert.equal(divZero.computedValue, '#DIV/0!');

  const badSyntax = validateFormulaSyntax('=SUM(A1:A5');
  assert.equal(badSyntax.valid, false);
});

test('QA Audit: detects missing sheet refs, division errors, and column inconsistencies', () => {
  const sheet: SheetData = {
    id: 's_qa',
    name: 'Model',
    rows: [
      ['Name', 'Num', 'Den', 'Ratio'],
      ['Row1', 10, 2, '=B2/C2'],
      ['Row2', 10, 0, '=B3/C3'],
      ['Row3', 10, 5, '=B4+C4'],
      ['Row4', 10, 5, '=MissingSheet!A1'],
    ],
    colWidths: {},
    rowHeights: {},
    cellStyles: {},
    frozenRows: 1,
    frozenCols: 0,
  };

  const issues = runWorkbookQAAudit([sheet]);
  assert.ok(issues.some((i) => i.cellRef === 'D2' && i.status === 'verified'));
  assert.ok(issues.some((i) => i.cellRef === 'D3' && i.status === 'mismatch' && i.actualResult === '#DIV/0!'));
  assert.ok(issues.some((i) => i.cellRef === 'D5' && i.status === 'mismatch' && i.actualResult === '#REF!'));
  assert.ok(issues.some((i) => i.cellRef === 'D:*' && i.status === 'warning'));
});

test('Workbook Parsing & CSV Safety: preserves >200 rows without 120-row cap and neutralizes CSV injection', () => {
  assert.equal(sanitizeCsvCell('=cmd|"/C calc"!A0'), `"'=cmd|""/C calc""!A0"`);
  assert.equal(sanitizeCsvCell('+SUM(1,2)'), `"'${'+SUM(1,2)'}"`);
  assert.equal(sanitizeCsvCell('@HYPERLINK("http://evil")'), `"'@HYPERLINK(""http://evil"")"`);
  assert.equal(sanitizeCsvCell('-1+1'), "'-1+1");
  assert.equal(sanitizeCsvCell('Normal Text'), 'Normal Text');

  const rows: (string | number)[][] = [['ID', 'Value']];
  for (let i = 1; i <= 250; i++) {
    rows.push([`Row-${i}`, i * 10]);
  }
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(rows);
  XLSX.utils.book_append_sheet(wb, ws, 'LargeData');
  const buf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;

  const parsed = parseWorkbookFile('large_250.xlsx', buf);
  assert.equal(parsed.sheets.length, 1);
  assert.equal(parsed.sheets[0].rows.length, 251);
  assert.equal(parsed.sheets[0].rows[250][0], 'Row-250');
  assert.equal(parsed.sheets[0].rows[250][1], 2500);
});

test('Data Prep: trim whitespace, remove duplicates, fill missing, normalize dates', () => {
  const sheet: SheetData = {
    id: 'dp1',
    name: 'Raw',
    rows: [
      ['Name', 'Amount', 'Date'],
      ['  Alice   Smith ', 100, '2026/01/15'],
      ['  Alice   Smith ', 100, '2026/01/15'],
      ['Bob', null, 'Jan 20, 2026'],
    ],
    colWidths: {},
    rowHeights: {},
    cellStyles: {},
    frozenRows: 1,
    frozenCols: 0,
  };

  const trimmed = previewDataPrep(sheet, { type: 'trim-whitespace', colIndex: 0 });
  assert.equal(trimmed.nextRows[1][0], 'Alice Smith');

  const deduped = previewDataPrep({ ...sheet, rows: trimmed.nextRows }, { type: 'remove-duplicates' });
  assert.equal(deduped.affectedCount, 1);

  const filled = previewDataPrep({ ...sheet, rows: deduped.nextRows }, { type: 'fill-missing', colIndex: 1, strategy: 'mean' });
  assert.equal(filled.nextRows[2][1], 100);

  const dated = previewDataPrep({ ...sheet, rows: filled.nextRows }, { type: 'normalize-dates', colIndex: 2 });
  assert.match(String(dated.nextRows[1][2]), /^\d{4}-\d{2}-\d{2}$/);
  assert.match(String(dated.nextRows[2][2]), /^\d{4}-\d{2}-\d{2}$/);
});

test('Analytics Engine: computes descriptive statistics, IQR outliers, and chart series', () => {
  const sheet: SheetData = {
    id: 'an1',
    name: 'Metrics',
    rows: [
      ['Month', 'Revenue'],
      ['Jan', 100],
      ['Feb', 110],
      ['Mar', 120],
      ['Apr', 130],
      ['May', 500],
    ],
    colWidths: {},
    rowHeights: {},
    cellStyles: {},
    frozenRows: 1,
    frozenCols: 0,
  };

  const report = analyzeSheet(sheet);
  assert.equal(report.rowCount, 5);
  const revCol = report.columns[1];
  assert.equal(revCol.detectedType, 'numeric');
  assert.equal(revCol.sum, 960);
  assert.equal(revCol.mean, 192);
  assert.equal(revCol.median, 120);
  assert.ok((revCol.outlierCount ?? 0) >= 1);
  assert.equal(revCol.forecastNext3?.length, 3);

  const series = buildChartSeries(report, 0, 1, 10);
  assert.equal(series.length, 5);
  assert.equal(series[0].label, 'Jan');
});

test('10,000-Question Bank: deterministic coverage across all 10,000 entries', () => {
  assert.equal(TOTAL_10K_QUESTIONS, 10000);
  const q1 = getQuestionByIndex(0);
  const q5000 = getQuestionByIndex(4999);
  const q10000 = getQuestionByIndex(9999);

  assert.equal(q1.id, 1);
  assert.equal(q5000.id, 5000);
  assert.equal(q10000.id, 10000);
  assert.ok(q1.modernFormula.startsWith('='));
  assert.ok(q10000.legacyFormula.startsWith('='));
  assert.equal(cellCoordsToRef(0, 0), 'A1');
});

test('Workbook Safety: clamps oversized imports and sanitizes corrupted workbook models', () => {
  // Build a 5,050-row x 105-col CSV to test row (5000) and column (100) import clamps
  const wideRow = ['Header', ...Array.from({ length: 104 }, (_, i) => `C${i + 2}`)].join(',');
  const lines = [wideRow];
  for (let r = 1; r < 5050; r++) {
    lines.push(String(r));
  }
  const buf = new TextEncoder().encode(lines.join('\n')).buffer;

  const parsed = parseWorkbookFile('oversized_import.csv', buf);
  assert.equal(parsed.sheets.length, 1);
  assert.equal(parsed.sheets[0].rows.length, MAX_IMPORT_ROWS);
  assert.equal(parsed.sheets[0].rows[0].length, MAX_IMPORT_COLS);
  assert.equal(parsed.sheets[0].rows[0][0], 'Header');

  // Empty sheets array or missing activeSheet gets repaired to a safe default sheet
  const repaired = sanitizeWorkbookModel({
    id: 'wb_bad',
    name: 'Broken Cache',
    activeSheet: 'NonExistent',
    sheets: [],
  });
  assert.ok(repaired);
  assert.equal(repaired.sheets.length, 1);
  assert.equal(repaired.activeSheet, repaired.sheets[0].name);
  assert.equal(sanitizeWorkbookModel({ bogus: true }), null);
});

test('Analytics Engine: parses comma-formatted currency and ignores Infinity/overflow strings', () => {
  const sheet: SheetData = {
    id: 'an_currency',
    name: 'Cashflow',
    rows: [
      ['Account', 'Amount'],
      ['Ops', '$1,234.56'],
      ['Sales', '$2,500'],
      ['Support', '$1,000'],
      ['OverflowTest', '1e999'],
    ],
    colWidths: {},
    rowHeights: {},
    cellStyles: {},
    frozenRows: 1,
    frozenCols: 0,
  };

  const report = analyzeSheet(sheet);
  const amountCol = report.columns[1];
  assert.equal(amountCol.detectedType, 'numeric');
  assert.equal(amountCol.sum, 4734.56);
  assert.ok(Number.isFinite(amountCol.mean));

  const series = buildChartSeries(report, 0, 1, 10);
  assert.equal(series[0].value, 1234.56);
  assert.equal(series[1].value, 2500);
  assert.equal(series[2].value, 1000);
  assert.equal(series[3].value, 0);
});

test('Formula Engine: extracts quoted sheet names with spaces in cell dependencies', () => {
  const deps = extractCellDependencies("=SUM('Sales Ledger'!B2:B10) + B1");
  assert.deepEqual(deps, ["'Sales Ledger'!B2:B10", 'B1']);
});
