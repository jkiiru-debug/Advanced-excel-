import type { CellValue, SheetData } from '../types/excel';
import { evaluateWorkbook } from './formulaEngine';

export interface ColumnStats {
  colIndex: number;
  header: string;
  detectedType: 'numeric' | 'categorical' | 'date' | 'mixed';
  totalCount: number;
  missingCount: number;
  uniqueCount: number;
  sum?: number;
  mean?: number;
  median?: number;
  min?: number;
  max?: number;
  stdDev?: number;
  outlierCount?: number;
  topCategories?: Array<{ label: string; count: number; share: number }>;
  trendSlope?: number;
  forecastNext3?: number[];
}

export interface SheetAnalyticsReport {
  sheetName: string;
  rowCount: number;
  colCount: number;
  totalCells: number;
  missingCells: number;
  completenessPct: number;
  duplicateRowCount: number;
  columns: ColumnStats[];
  evaluatedRows: CellValue[][];
}

function isLikelyDate(val: CellValue): boolean {
  if (typeof val !== 'string') return false;
  const trimmed = val.trim();
  if (!trimmed || /^\d+(\.\d+)?$/.test(trimmed)) return false;
  return /^\d{4}-\d{2}(-\d{2})?/.test(trimmed) || /^\d{1,2}\/\d{1,2}\/\d{2,4}$/.test(trimmed);
}

export function analyzeSheet(sheet: SheetData): SheetAnalyticsReport {
  const evalResult = evaluateWorkbook([sheet]);
  const evaluatedRows = evalResult.sheets[sheet.name]?.computedRows || sheet.rows;

  // Determine non-empty data bounds (skip trailing blank rows)
  let lastNonEmptyRow = 0;
  let lastNonEmptyCol = 0;
  for (let r = 0; r < evaluatedRows.length; r++) {
    const row = evaluatedRows[r] || [];
    for (let c = 0; c < row.length; c++) {
      const v = row[c];
      if (v !== null && v !== undefined && v !== '') {
        if (r > lastNonEmptyRow) lastNonEmptyRow = r;
        if (c > lastNonEmptyCol) lastNonEmptyCol = c;
      }
    }
  }

  const headerRow = evaluatedRows[0] || [];
  const dataRows = evaluatedRows.slice(1, lastNonEmptyRow + 1);
  const colCount = lastNonEmptyCol + 1;
  const rowCount = dataRows.length;

  // Duplicate row detection
  const seenRows = new Set<string>();
  let duplicateRowCount = 0;
  for (const row of dataRows) {
    const sig = JSON.stringify(row.slice(0, colCount));
    if (seenRows.has(sig)) duplicateRowCount += 1;
    else seenRows.add(sig);
  }

  let missingCells = 0;
  const columns: ColumnStats[] = [];

  for (let c = 0; c < colCount; c++) {
    const header = String(headerRow[c] ?? `Column ${c + 1}`);
    const values: CellValue[] = dataRows.map((r) => r[c] ?? null);

    let missingCount = 0;
    const nums: number[] = [];
    const dateCountList: number[] = [];
    const catMap = new Map<string, number>();
    const uniqueSet = new Set<string>();

    for (const v of values) {
      if (v === null || v === undefined || v === '') {
        missingCount += 1;
        missingCells += 1;
        continue;
      }
      uniqueSet.add(String(v));
      if (typeof v === 'number' && Number.isFinite(v)) {
        nums.push(v);
      } else if (isLikelyDate(v)) {
        dateCountList.push(1);
        catMap.set(String(v), (catMap.get(String(v)) || 0) + 1);
      } else {
        const trimmedStr = String(v).trim();
        const normalizedStr = trimmedStr.replace(/[$,%\s,]/g, '');
        const parsed = Number(normalizedStr);
        if (
          trimmedStr !== '' &&
          normalizedStr !== '' &&
          /^[-+$0-9.,%\s]+$/.test(trimmedStr) &&
          Number.isFinite(parsed)
        ) {
          nums.push(parsed);
        } else {
          catMap.set(String(v), (catMap.get(String(v)) || 0) + 1);
        }
      }
    }

    const nonMissing = rowCount - missingCount;
    let detectedType: ColumnStats['detectedType'] = 'categorical';
    if (nonMissing > 0 && nums.length / nonMissing >= 0.7) {
      detectedType = 'numeric';
    } else if (nonMissing > 0 && dateCountList.length / nonMissing >= 0.7) {
      detectedType = 'date';
    } else if (nums.length > 0 && catMap.size > 0) {
      detectedType = 'mixed';
    }

    const stat: ColumnStats = {
      colIndex: c,
      header,
      detectedType,
      totalCount: rowCount,
      missingCount,
      uniqueCount: uniqueSet.size,
    };

    if (nums.length > 0 && detectedType === 'numeric') {
      const sorted = [...nums].sort((a, b) => a - b);
      const sum = nums.reduce((acc, n) => acc + n, 0);
      const mean = sum / nums.length;
      const mid = Math.floor(sorted.length / 2);
      const median = sorted.length % 2 === 0 ? (sorted[mid - 1] + sorted[mid]) / 2 : sorted[mid];
      const variance = nums.reduce((acc, n) => acc + Math.pow(n - mean, 2), 0) / nums.length;
      const stdDev = Math.sqrt(variance);

      const q1 = sorted[Math.floor(sorted.length * 0.25)];
      const q3 = sorted[Math.floor(sorted.length * 0.75)];
      const iqr = q3 - q1;
      const lowerFence = q1 - 1.5 * iqr;
      const upperFence = q3 + 1.5 * iqr;
      const outlierCount = nums.filter((n) => n < lowerFence || n > upperFence).length;

      // Simple OLS linear trend
      let trendSlope = 0;
      let forecastNext3: number[] = [];
      if (nums.length >= 3) {
        const n = nums.length;
        const xMean = (n - 1) / 2;
        let numSum = 0;
        let denSum = 0;
        for (let i = 0; i < n; i++) {
          numSum += (i - xMean) * (nums[i] - mean);
          denSum += (i - xMean) * (i - xMean);
        }
        trendSlope = denSum === 0 ? 0 : numSum / denSum;
        const intercept = mean - trendSlope * xMean;
        forecastNext3 = [
          Math.round((intercept + trendSlope * n) * 100) / 100,
          Math.round((intercept + trendSlope * (n + 1)) * 100) / 100,
          Math.round((intercept + trendSlope * (n + 2)) * 100) / 100,
        ];
      }

      stat.sum = Math.round(sum * 100) / 100;
      stat.mean = Math.round(mean * 100) / 100;
      stat.median = Math.round(median * 100) / 100;
      stat.min = sorted[0];
      stat.max = sorted[sorted.length - 1];
      stat.stdDev = Math.round(stdDev * 100) / 100;
      stat.outlierCount = outlierCount;
      stat.trendSlope = Math.round(trendSlope * 100) / 100;
      stat.forecastNext3 = forecastNext3;
    }

    if (catMap.size > 0) {
      stat.topCategories = Array.from(catMap.entries())
        .sort((a, b) => b[1] - a[1])
        .slice(0, 8)
        .map(([label, count]) => ({
          label,
          count,
          share: nonMissing > 0 ? Math.round((count / nonMissing) * 1000) / 10 : 0,
        }));
    }

    columns.push(stat);
  }

  const totalCells = Math.max(rowCount * colCount, 1);
  const completenessPct = Math.round(((totalCells - missingCells) / totalCells) * 1000) / 10;

  return {
    sheetName: sheet.name,
    rowCount,
    colCount,
    totalCells,
    missingCells,
    completenessPct,
    duplicateRowCount,
    columns,
    evaluatedRows,
  };
}

export function buildChartSeries(
  report: SheetAnalyticsReport,
  labelColIndex: number,
  valueColIndex: number,
  maxPoints = 20,
): Array<{ label: string; value: number; rowIndex: number }> {
  const dataRows = report.evaluatedRows.slice(1, report.rowCount + 1);
  const points: Array<{ label: string; value: number; rowIndex: number }> = [];

  for (let i = 0; i < dataRows.length; i++) {
    const row = dataRows[i] || [];
    const rawLabel = row[labelColIndex];
    const rawVal = row[valueColIndex];
    const label = rawLabel !== null && rawLabel !== undefined && rawLabel !== '' ? String(rawLabel) : `Row ${i + 2}`;
    if (label.toUpperCase().startsWith('TOTAL') || label.toUpperCase().startsWith('SUMMARY')) continue;

    if (labelColIndex < 0 || valueColIndex < 0) continue;
    let num =
      typeof rawVal === 'number'
        ? rawVal
        : Number(String(rawVal ?? '').replace(/[$,%\s,]/g, ''));
    if (!Number.isFinite(num)) num = 0;
    points.push({ label, value: num, rowIndex: i + 2 });
    if (points.length >= maxPoints) break;
  }

  return points;
}
