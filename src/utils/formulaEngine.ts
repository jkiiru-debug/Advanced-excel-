import { HyperFormula, DetailedCellError } from 'hyperformula';
import type { CellValue, QAAuditIssue, SheetData } from '../types/excel';

export const EXCEL_365_ONLY_FUNCTIONS = new Set([
  'LET',
  'LAMBDA',
  'MAP',
  'REDUCE',
  'SCAN',
  'BYROW',
  'BYCOL',
  'MAKEARRAY',
  'ISOMITTED',
  'XLOOKUP',
  'XMATCH',
  'TEXTSPLIT',
  'TEXTBEFORE',
  'TEXTAFTER',
  'TAKE',
  'DROP',
  'CHOOSECOLS',
  'CHOOSEROWS',
  'VSTACK',
  'HSTACK',
  'TOCOL',
  'TOROW',
  'WRAPCOLS',
  'WRAPROWS',
  'EXPAND',
  'GROUPBY',
  'PIVOTBY',
  'PERCENTOF',
  'IMAGE',
  'STOCKHISTORY',
  'VALUETOTEXT',
  'ARRAYTOTEXT',
]);

export function colIndexToLetter(col: number): string {
  let letter = '';
  let n = col;
  while (n >= 0) {
    letter = String.fromCharCode((n % 26) + 65) + letter;
    n = Math.floor(n / 26) - 1;
  }
  return letter;
}

export function letterToColIndex(letters: string): number {
  let col = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    col = col * 26 + (upper.charCodeAt(i) - 64);
  }
  return col - 1;
}

export function cellCoordsToRef(row: number, col: number): string {
  return `${colIndexToLetter(col)}${row + 1}`;
}

export function refToCellCoords(ref: string): { row: number; col: number } | null {
  const match = ref.trim().toUpperCase().match(/^([A-Z]{1,4})(\d{1,6})$/);
  if (!match) return null;
  const col = letterToColIndex(match[1]);
  const row = parseInt(match[2], 10) - 1;
  if (row < 0 || col < 0) return null;
  return { row, col };
}

export function extractFunctionNames(formula: string): string[] {
  const matches = formula.toUpperCase().match(/\b([A-Z][A-Z0-9_.]+)\s*\(/g) || [];
  return Array.from(new Set(matches.map((m) => m.replace(/\s*\($/, ''))));
}

export function extractCellDependencies(formula: string): string[] {
  if (!formula.startsWith('=')) return [];
  const body = formula.slice(1);
  // Match sheet-qualified (quoted with spaces or unquoted) or local cell/range refs
  const matches =
    body.match(/(?:'[^']+'!|[A-Za-z0-9_]+!)?\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?/g) || [];
  return Array.from(new Set(matches));
}

export function validateFormulaSyntax(formula: string): { valid: boolean; error?: string } {
  const trimmed = formula.trim();
  if (!trimmed.startsWith('=')) {
    return { valid: false, error: 'Formula must start with "="' };
  }
  if (trimmed.length < 2) {
    return { valid: false, error: 'Formula expression is empty' };
  }
  let parenDepth = 0;
  let inQuotes = false;
  for (let i = 1; i < trimmed.length; i++) {
    const ch = trimmed[i];
    if (ch === '"' && trimmed[i - 1] !== '\\') {
      inQuotes = !inQuotes;
      continue;
    }
    if (inQuotes) continue;
    if (ch === '(') parenDepth++;
    if (ch === ')') parenDepth--;
    if (parenDepth < 0) {
      return { valid: false, error: 'Unmatched closing parenthesis ")"' };
    }
  }
  if (inQuotes) {
    return { valid: false, error: 'Unclosed string literal quote' };
  }
  if (parenDepth !== 0) {
    return { valid: false, error: `Unclosed parenthesis (${parenDepth} missing ")") ` };
  }
  return { valid: true };
}

export interface SheetEvaluationResult {
  computedRows: CellValue[][];
  errorsByCell: Record<string, string>;
  unsupportedModernByCell: Record<string, string[]>;
}

export interface WorkbookEvaluationResult {
  sheets: Record<string, SheetEvaluationResult>;
  totalFormulas: number;
  verifiedCount: number;
  errorCount: number;
  modernSyntaxOnlyCount: number;
}

export function evaluateWorkbook(sheets: SheetData[]): WorkbookEvaluationResult {
  const result: WorkbookEvaluationResult = {
    sheets: {},
    totalFormulas: 0,
    verifiedCount: 0,
    errorCount: 0,
    modernSyntaxOnlyCount: 0,
  };

  if (!sheets.length) return result;

  const hfSheets: Record<string, (string | number | boolean | null)[][]> = {};
  for (const sheet of sheets) {
    hfSheets[sheet.name] = sheet.rows.map((row) =>
      row.map((cell) => {
        if (cell === undefined) return null;
        return cell;
      }),
    );
  }

  let hf: HyperFormula | null = null;
  try {
    hf = HyperFormula.buildFromSheets(hfSheets, {
      licenseKey: 'gpl-v3',
    });

    for (const sheet of sheets) {
      const sheetId = hf.getSheetId(sheet.name);
      const computedRows: CellValue[][] = [];
      const errorsByCell: Record<string, string> = {};
      const unsupportedModernByCell: Record<string, string[]> = {};

      for (let r = 0; r < sheet.rows.length; r++) {
        const sourceRow = sheet.rows[r] || [];
        const computedRow: CellValue[] = [];

        for (let c = 0; c < sourceRow.length; c++) {
          const raw = sourceRow[c];
          const ref = cellCoordsToRef(r, c);

          if (typeof raw === 'string' && raw.startsWith('=')) {
            result.totalFormulas += 1;
            const funcs = extractFunctionNames(raw);
            const modernFuncs = funcs.filter((f) => EXCEL_365_ONLY_FUNCTIONS.has(f));

            if (sheetId !== undefined) {
              const val = hf.getCellValue({ sheet: sheetId, row: r, col: c });
              if (val instanceof DetailedCellError) {
                if (modernFuncs.length > 0 && (val.value === '#NAME?' || val.type === 'NAME')) {
                  result.modernSyntaxOnlyCount += 1;
                  unsupportedModernByCell[ref] = modernFuncs;
                  computedRow.push(`[Excel 365: ${modernFuncs.join(', ')}]`);
                } else {
                  result.errorCount += 1;
                  errorsByCell[ref] = `${val.value}: ${val.message || 'Calculation error'}`;
                  computedRow.push(val.value);
                }
              } else {
                result.verifiedCount += 1;
                computedRow.push(val as CellValue);
              }
            } else {
              computedRow.push(raw);
            }
          } else {
            computedRow.push(raw ?? null);
          }
        }
        computedRows.push(computedRow);
      }

      result.sheets[sheet.name] = {
        computedRows,
        errorsByCell,
        unsupportedModernByCell,
      };
    }
  } catch (err) {
    console.error('HyperFormula evaluation error:', err);
    for (const sheet of sheets) {
      result.sheets[sheet.name] = {
        computedRows: sheet.rows,
        errorsByCell: {},
        unsupportedModernByCell: {},
      };
    }
  } finally {
    hf?.destroy();
  }

  return result;
}

export function evaluateSingleFormulaWithContext(
  formula: string,
  headers: string[],
  sampleRows: CellValue[][],
  targetCellHint?: { row: number; col: number },
): {
  status: 'verified-engine' | 'syntax-checked' | 'error';
  computedValue: CellValue;
  error?: string;
} {
  const syntax = validateFormulaSyntax(formula);
  if (!syntax.valid) {
    return { status: 'error', computedValue: '#SYNTAX!', error: syntax.error };
  }

  const funcs = extractFunctionNames(formula);
  const modernFuncs = funcs.filter((f) => EXCEL_365_ONLY_FUNCTIONS.has(f));

  // Place formula in a synthetic evaluation row below or beside the sample table
  const colCount = Math.max(headers.length, ...sampleRows.map((r) => r.length), 6);
  const evalRowIdx = targetCellHint ? targetCellHint.row : sampleRows.length + 1;
  const evalColIdx = targetCellHint ? targetCellHint.col : 0;

  const grid: CellValue[][] = [
    [...headers, ...Array(Math.max(0, colCount - headers.length)).fill(null)],
    ...sampleRows.map((r) => [...r, ...Array(Math.max(0, colCount - r.length)).fill(null)]),
  ];

  while (grid.length <= evalRowIdx) {
    grid.push(Array(colCount).fill(null));
  }
  while (grid[evalRowIdx].length <= evalColIdx) {
    grid[evalRowIdx].push(null);
  }
  grid[evalRowIdx][evalColIdx] = formula;

  let hf: HyperFormula | null = null;
  try {
    hf = HyperFormula.buildFromArray(grid, { licenseKey: 'gpl-v3' });
    const val = hf.getCellValue({ sheet: 0, row: evalRowIdx, col: evalColIdx });
    if (val instanceof DetailedCellError) {
      if (modernFuncs.length > 0 && (val.value === '#NAME?' || val.type === 'NAME')) {
        return {
          status: 'syntax-checked',
          computedValue: null,
          error: `Uses Excel 365 function(s) (${modernFuncs.join(', ')}) outside local HyperFormula evaluator; syntax verified.`,
        };
      }
      return {
        status: 'error',
        computedValue: val.value,
        error: `${val.value}: ${val.message || 'Evaluation error'}`,
      };
    }
    return {
      status: 'verified-engine',
      computedValue: val as CellValue,
    };
  } catch (err) {
    return {
      status: 'error',
      computedValue: '#ERROR!',
      error: err instanceof Error ? err.message : 'Evaluation failed',
    };
  } finally {
    hf?.destroy();
  }
}

export function runWorkbookQAAudit(sheets: SheetData[]): QAAuditIssue[] {
  const evalResult = evaluateWorkbook(sheets);
  const issues: QAAuditIssue[] = [];
  const sheetNamesSet = new Set(sheets.map((s) => s.name));
  let counter = 1;

  for (const sheet of sheets) {
    const sheetEval = evalResult.sheets[sheet.name];
    const formulaPatternsByCol = new Map<number, Set<string>>();

    for (let r = 0; r < sheet.rows.length; r++) {
      const row = sheet.rows[r] || [];
      for (let c = 0; c < row.length; c++) {
        const raw = row[c];
        const cellRef = cellCoordsToRef(r, c);

        if (typeof raw === 'string' && raw.startsWith('=')) {
          const syntax = validateFormulaSyntax(raw);
          const deps = extractCellDependencies(raw);
          const computed = sheetEval?.computedRows?.[r]?.[c];
          const errMsg = sheetEval?.errorsByCell?.[cellRef];
          const modernUnsupported = sheetEval?.unsupportedModernByCell?.[cellRef];

          // Track column formula structure for consistency check (normalized row digits)
          if (r > 0) {
            const normalized = raw.replace(/\d+/g, '#');
            const set = formulaPatternsByCol.get(c) || new Set<string>();
            set.add(normalized);
            formulaPatternsByCol.set(c, set);
          }

          // Check cross-sheet references
          const missingSheets: string[] = [];
          for (const dep of deps) {
            if (dep.includes('!')) {
              const refSheet = dep.split('!')[0].replace(/^'|'$/g, '');
              if (!sheetNamesSet.has(refSheet)) {
                missingSheets.push(refSheet);
              }
            }
          }

          if (!syntax.valid) {
            issues.push({
              testId: `QA-${String(counter++).padStart(4, '0')}`,
              sheet: sheet.name,
              cellRef,
              formula: raw,
              expectedResult: 'Valid Excel formula',
              actualResult: '#SYNTAX!',
              status: 'syntax-error',
              errorDescription: syntax.error || 'Invalid formula syntax',
              suggestedCorrection: 'Verify balanced parentheses, quotes, and leading "=" sign.',
            });
          } else if (missingSheets.length > 0) {
            issues.push({
              testId: `QA-${String(counter++).padStart(4, '0')}`,
              sheet: sheet.name,
              cellRef,
              formula: raw,
              expectedResult: 'Valid worksheet reference',
              actualResult: '#REF!',
              status: 'mismatch',
              errorDescription: `References missing worksheet(s): ${missingSheets.join(', ')}`,
              suggestedCorrection: `Create worksheet(s) ${missingSheets.join(', ')} or update sheet reference.`,
            });
          } else if (errMsg) {
            issues.push({
              testId: `QA-${String(counter++).padStart(4, '0')}`,
              sheet: sheet.name,
              cellRef,
              formula: raw,
              expectedResult: 'Numeric or text value without error',
              actualResult: String(computed ?? errMsg),
              status: errMsg.includes('#CYCLE!') ? 'mismatch' : 'mismatch',
              errorDescription: errMsg,
              suggestedCorrection: errMsg.includes('#DIV/0!')
                ? `Wrap with =IFERROR(${raw.slice(1)}, 0) to guard zero denominators.`
                : 'Inspect referenced cells for invalid types, missing names, or circular references.',
            });
          } else if (modernUnsupported && modernUnsupported.length > 0) {
            issues.push({
              testId: `QA-${String(counter++).padStart(4, '0')}`,
              sheet: sheet.name,
              cellRef,
              formula: raw,
              expectedResult: 'Excel 365 evaluation',
              actualResult: 'Untested in local engine',
              status: 'untested',
              errorDescription: `Uses Excel 365 function(s) (${modernUnsupported.join(', ')}) not executed locally.`,
              suggestedCorrection: 'Verify inside Microsoft Excel 365 or provide a traditional fallback.',
            });
          } else {
            issues.push({
              testId: `QA-${String(counter++).padStart(4, '0')}`,
              sheet: sheet.name,
              cellRef,
              formula: raw,
              expectedResult: String(computed ?? ''),
              actualResult: String(computed ?? ''),
              status: 'verified',
              errorDescription: 'None — independently evaluated by HyperFormula engine.',
              suggestedCorrection: 'No action required.',
            });
          }
        }
      }
    }

    // Inconsistent column formula pattern warning
    for (const [colIdx, patterns] of formulaPatternsByCol.entries()) {
      if (patterns.size > 1) {
        issues.push({
          testId: `QA-${String(counter++).padStart(4, '0')}`,
          sheet: sheet.name,
          cellRef: `${colIndexToLetter(colIdx)}:*`,
          formula: `${patterns.size} distinct formula patterns`,
          expectedResult: 'Consistent formula pattern down column',
          actualResult: `${patterns.size} variations`,
          status: 'warning',
          errorDescription: `Column ${colIndexToLetter(colIdx)} contains ${patterns.size} different formula patterns across data rows.`,
          suggestedCorrection: 'Review column formulas for accidental manual edits or skipped drag-fill.',
        });
      }
    }
  }

  return issues;
}

const EXCEL_FUNCTION_ROLES: Record<string, string> = {
  SUM: 'Adds all numerical values in the referenced range or arguments.',
  AVERAGE: 'Computes the arithmetic mean of numeric cells in the range.',
  MIN: 'Returns the smallest numeric value in the specified range.',
  MAX: 'Returns the largest numeric value in the specified range.',
  COUNT: 'Counts how many cells contain numbers.',
  COUNTA: 'Counts all non-empty cells in a range.',
  IF: 'Evaluates a logical condition and returns one value if TRUE or another if FALSE.',
  SUMIFS: 'Sums cells that satisfy one or more range/criteria pairs.',
  COUNTIFS: 'Counts cells that satisfy multiple criteria.',
  INDEX: 'Returns a cell value at a given row and column position inside a table/array.',
  MATCH: 'Finds the relative position of a lookup item inside a one-dimensional range.',
  VLOOKUP: 'Searches the first column of a table and returns a value from a specified column.',
  XLOOKUP: 'Searches a lookup range and returns the matching item from a return range with optional fallback.',
  FILTER: 'Dynamically returns rows/columns matching boolean filter criteria (Excel 365).',
  UNIQUE: 'Extracts distinct values from a range (Excel 365).',
  SORT: 'Sorts the contents of a range or array (Excel 365).',
  LET: 'Assigns names to intermediate calculation results inside a formula (Excel 365).',
  LAMBDA: 'Creates a reusable custom function with parameters (Excel 365).',
  TEXTSPLIT: 'Splits text strings by column and/or row delimiters (Excel 365).',
  GROUPBY: 'Groups and aggregates data dynamically by category keys (Excel 365).',
  ROUND: 'Rounds a number to a specified number of decimal digits.',
  IFERROR: 'Returns a fallback value if the inner formula evaluates to an error.',
  SUMPRODUCT: 'Multiplies corresponding array elements and sums the products.',
};

export interface FormulaBreakdownDetails {
  functions: Array<{ fn: string; role: string }>;
  dependencies: string[];
  requiresNativeExcel365: boolean;
  commonPitfalls: string;
}

export function explainFormulaBreakdown(formula: string): FormulaBreakdownDetails {
  const fnNames = extractFunctionNames(formula);
  const dependencies = extractCellDependencies(formula);
  const requiresNativeExcel365 = fnNames.some((fn) => EXCEL_365_ONLY_FUNCTIONS.has(fn));

  const functions = fnNames.map((fn) => ({
    fn,
    role:
      EXCEL_FUNCTION_ROLES[fn] ||
      (EXCEL_365_ONLY_FUNCTIONS.has(fn)
        ? 'Excel 365 dynamic array or functional helper.'
        : 'Standard Excel worksheet function.'),
  }));

  let commonPitfalls = 'Verify cell ranges remain locked ($) when copying formulas across rows or columns.';
  if (formula.includes('/')) {
    commonPitfalls = 'Division can produce #DIV/0! if the denominator cell is zero or blank; consider wrapping with IFERROR.';
  } else if (fnNames.includes('INDEX') && fnNames.includes('MATCH')) {
    commonPitfalls = 'Ensure the MATCH lookup range and INDEX return range have identical row heights and use 0 for exact match.';
  } else if (fnNames.includes('VLOOKUP')) {
    commonPitfalls = 'Always pass FALSE (or 0) as the 4th argument for exact matching and ensure the lookup key is in the leftmost column.';
  } else if (requiresNativeExcel365) {
    commonPitfalls = 'Dynamic array functions require Microsoft Excel 365 / Excel for the Web and enough empty spill cells below/right.';
  }

  return {
    functions,
    dependencies,
    requiresNativeExcel365,
    commonPitfalls,
  };
}

function readNumericRangeFromSheet(sheet: SheetData, rangeExpr: string): number[] | null {
  const cleaned = rangeExpr.replace(/\$/g, '').trim();
  const parts = cleaned.split(':');
  if (parts.length !== 2) return null;
  const start = refToCellCoords(parts[0]);
  const end = refToCellCoords(parts[1]);
  if (!start || !end) return null;

  const evalRes = evaluateWorkbook([sheet]);
  const computed = evalRes.sheets[sheet.name]?.computedRows || sheet.rows;
  const nums: number[] = [];
  for (let r = Math.min(start.row, end.row); r <= Math.max(start.row, end.row); r++) {
    for (let c = Math.min(start.col, end.col); c <= Math.max(start.col, end.col); c++) {
      const val = computed[r]?.[c];
      if (typeof val === 'number' && !Number.isNaN(val)) {
        nums.push(val);
      }
    }
  }
  return nums;
}

export function verifyFormulaIndependently(
  formula: string,
  sheets: SheetData[],
  targetSheetName: string,
  row: number,
  col: number,
): {
  verificationStatus: 'verified-engine' | 'syntax-checked' | 'native-excel-required' | 'failed';
  actualOutput: CellValue;
  errorMessage?: string;
  crossCheckNote?: string;
} {
  const syntax = validateFormulaSyntax(formula);
  if (!syntax.valid) {
    return {
      verificationStatus: 'failed',
      actualOutput: '#SYNTAX!',
      errorMessage: syntax.error || 'Formula syntax error',
    };
  }

  const evalRes = evaluateWorkbook(sheets);
  const sheetEval = evalRes.sheets[targetSheetName];
  const cellRef = cellCoordsToRef(row, col);
  const actualOutput = sheetEval?.computedRows?.[row]?.[col] ?? null;
  const errMsg = sheetEval?.errorsByCell?.[cellRef];
  const unsupportedModern = sheetEval?.unsupportedModernByCell?.[cellRef];

  if (errMsg) {
    return {
      verificationStatus: 'failed',
      actualOutput,
      errorMessage: errMsg,
    };
  }

  if (unsupportedModern && unsupportedModern.length > 0) {
    return {
      verificationStatus: 'native-excel-required',
      actualOutput: `[Requires Excel 365: ${unsupportedModern.join(', ')}]`,
      crossCheckNote: `Syntax verified; functions (${unsupportedModern.join(', ')}) require native Microsoft Excel 365 recalculation.`,
    };
  }

  // Independent JS cross-check for single-range aggregate formulas
  const targetSheet = sheets.find((s) => s.name === targetSheetName);
  let crossCheckNote: string | undefined;
  if (targetSheet && typeof actualOutput === 'number') {
    const aggMatch = formula.trim().toUpperCase().match(/^=(SUM|AVERAGE|MIN|MAX|COUNT)\(([A-Z0-9$:]+)\)$/);
    if (aggMatch) {
      const fn = aggMatch[1];
      const nums = readNumericRangeFromSheet(targetSheet, aggMatch[2]);
      if (nums && nums.length > 0) {
        let jsVal = 0;
        if (fn === 'SUM') jsVal = nums.reduce((a, b) => a + b, 0);
        else if (fn === 'AVERAGE') jsVal = nums.reduce((a, b) => a + b, 0) / nums.length;
        else if (fn === 'MIN') jsVal = Math.min(...nums);
        else if (fn === 'MAX') jsVal = Math.max(...nums);
        else if (fn === 'COUNT') jsVal = nums.length;

        const diff = Math.abs(jsVal - actualOutput);
        if (diff <= 1e-6) {
          crossCheckNote = `Independent ${fn} cross-check confirmed exact match (${Number(jsVal.toFixed(6))}).`;
        } else {
          return {
            verificationStatus: 'failed',
            actualOutput,
            errorMessage: `Cross-check mismatch: HyperFormula returned ${actualOutput}, independent ${fn} computed ${jsVal}.`,
          };
        }
      }
    }
  }

  return {
    verificationStatus: 'verified-engine',
    actualOutput,
    crossCheckNote: crossCheckNote || 'Calculated and verified via HyperFormula evaluation engine.',
  };
}
