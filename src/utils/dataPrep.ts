import type { CellValue, SheetData } from '../types/excel';

export type DataPrepOperation =
  | { type: 'trim-whitespace'; colIndex?: number }
  | { type: 'case-convert'; colIndex: number; mode: 'upper' | 'lower' | 'title' }
  | { type: 'remove-duplicates' }
  | { type: 'fill-missing'; colIndex: number; strategy: 'zero' | 'na' | 'mean' }
  | { type: 'normalize-dates'; colIndex: number }
  | { type: 'find-replace'; colIndex?: number; find: string; replace: string }
  | { type: 'split-column'; colIndex: number; delimiter: string }
  | { type: 'merge-columns'; colA: number; colB: number; separator: string; newHeader: string };

export interface DataPrepPreviewResult {
  nextRows: CellValue[][];
  affectedCount: number;
  summary: string;
  sampleChanges: Array<{ row: number; col: number; before: CellValue; after: CellValue }>;
}

function toTitleCase(input: string): string {
  return input
    .toLowerCase()
    .replace(/\b\w/g, (ch) => ch.toUpperCase());
}

function tryNormalizeIsoDate(raw: CellValue): CellValue {
  if (typeof raw !== 'string') return raw;
  const trimmed = raw.trim();
  if (!trimmed) return raw;
  const parsed = Date.parse(trimmed);
  if (Number.isNaN(parsed)) return raw;
  const d = new Date(parsed);
  if (d.getFullYear() < 1900 || d.getFullYear() > 2100) return raw;
  return d.toISOString().slice(0, 10);
}

function findDataEndRow(rows: CellValue[][]): number {
  let last = 0;
  for (let r = 0; r < rows.length; r++) {
    if ((rows[r] || []).some((c) => c !== null && c !== undefined && c !== '')) {
      last = r;
    }
  }
  return last;
}

export function previewDataPrep(sheet: SheetData, op: DataPrepOperation): DataPrepPreviewResult {
  const rows = sheet.rows.map((r) => [...r]);
  const lastRow = findDataEndRow(rows);
  const sampleChanges: DataPrepPreviewResult['sampleChanges'] = [];
  let affectedCount = 0;

  if (op.type === 'trim-whitespace') {
    for (let r = 0; r <= lastRow; r++) {
      for (let c = 0; c < rows[r].length; c++) {
        if (op.colIndex !== undefined && c !== op.colIndex) continue;
        const val = rows[r][c];
        if (typeof val === 'string') {
          const cleaned = val.replace(/\s+/g, ' ').trim();
          if (cleaned !== val) {
            if (sampleChanges.length < 15) sampleChanges.push({ row: r + 1, col: c + 1, before: val, after: cleaned });
            rows[r][c] = cleaned;
            affectedCount += 1;
          }
        }
      }
    }
    return {
      nextRows: rows,
      affectedCount,
      summary: `Trimmed extra whitespace across ${affectedCount} cell(s).`,
      sampleChanges,
    };
  }

  if (op.type === 'case-convert') {
    for (let r = 1; r <= lastRow; r++) {
      const val = rows[r]?.[op.colIndex];
      if (typeof val === 'string' && val.trim() !== '') {
        const next =
          op.mode === 'upper' ? val.toUpperCase() : op.mode === 'lower' ? val.toLowerCase() : toTitleCase(val);
        if (next !== val) {
          if (sampleChanges.length < 15) sampleChanges.push({ row: r + 1, col: op.colIndex + 1, before: val, after: next });
          rows[r][op.colIndex] = next;
          affectedCount += 1;
        }
      }
    }
    return {
      nextRows: rows,
      affectedCount,
      summary: `Converted ${affectedCount} cell(s) in column ${op.colIndex + 1} to ${op.mode} case.`,
      sampleChanges,
    };
  }

  if (op.type === 'remove-duplicates') {
    const header = rows[0] || [];
    const kept: CellValue[][] = [header];
    const seen = new Set<string>();
    for (let r = 1; r <= lastRow; r++) {
      const row = rows[r] || [];
      const isBlank = row.every((c) => c === null || c === undefined || c === '');
      if (isBlank) continue;
      const sig = JSON.stringify(row);
      if (seen.has(sig)) {
        affectedCount += 1;
        if (sampleChanges.length < 15) {
          sampleChanges.push({ row: r + 1, col: 1, before: String(row[0] ?? ''), after: '[REMOVED DUPLICATE]' });
        }
      } else {
        seen.add(sig);
        kept.push(row);
      }
    }
    while (kept.length < rows.length) {
      kept.push(Array(header.length).fill(null));
    }
    return {
      nextRows: kept,
      affectedCount,
      summary: `Identified and removed ${affectedCount} duplicate row(s).`,
      sampleChanges,
    };
  }

  if (op.type === 'fill-missing') {
    let fillVal: CellValue = 0;
    if (op.strategy === 'na') fillVal = 'N/A';
    else if (op.strategy === 'mean') {
      const nums: number[] = [];
      for (let r = 1; r <= lastRow; r++) {
        const v = rows[r]?.[op.colIndex];
        if (typeof v === 'number' && !Number.isNaN(v)) nums.push(v);
      }
      fillVal = nums.length ? Math.round((nums.reduce((a, b) => a + b, 0) / nums.length) * 100) / 100 : 0;
    }

    for (let r = 1; r <= lastRow; r++) {
      const v = rows[r]?.[op.colIndex];
      if (v === null || v === undefined || v === '') {
        if (sampleChanges.length < 15) sampleChanges.push({ row: r + 1, col: op.colIndex + 1, before: '(empty)', after: fillVal });
        rows[r][op.colIndex] = fillVal;
        affectedCount += 1;
      }
    }
    return {
      nextRows: rows,
      affectedCount,
      summary: `Filled ${affectedCount} missing cell(s) with "${fillVal}".`,
      sampleChanges,
    };
  }

  if (op.type === 'normalize-dates') {
    for (let r = 1; r <= lastRow; r++) {
      const v = rows[r]?.[op.colIndex];
      const next = tryNormalizeIsoDate(v);
      if (next !== v) {
        if (sampleChanges.length < 15) sampleChanges.push({ row: r + 1, col: op.colIndex + 1, before: v, after: next });
        rows[r][op.colIndex] = next;
        affectedCount += 1;
      }
    }
    return {
      nextRows: rows,
      affectedCount,
      summary: `Normalized ${affectedCount} date value(s) to ISO YYYY-MM-DD format.`,
      sampleChanges,
    };
  }

  if (op.type === 'find-replace') {
    if (!op.find) {
      return { nextRows: rows, affectedCount: 0, summary: 'Enter a search string to preview replacements.', sampleChanges };
    }
    for (let r = 0; r <= lastRow; r++) {
      for (let c = 0; c < rows[r].length; c++) {
        if (op.colIndex !== undefined && c !== op.colIndex) continue;
        const v = rows[r][c];
        if (typeof v === 'string' && v.includes(op.find)) {
          const next = v.split(op.find).join(op.replace);
          if (sampleChanges.length < 15) sampleChanges.push({ row: r + 1, col: c + 1, before: v, after: next });
          rows[r][c] = next;
          affectedCount += 1;
        }
      }
    }
    return {
      nextRows: rows,
      affectedCount,
      summary: `Replaced "${op.find}" with "${op.replace}" in ${affectedCount} cell(s).`,
      sampleChanges,
    };
  }

  if (op.type === 'split-column') {
    const delim = op.delimiter || ',';
    const nextRows = rows.map((row, rIdx) => {
      const val = row[op.colIndex];
      if (rIdx === 0) {
        const hdr = String(val ?? `Col ${op.colIndex + 1}`);
        return [...row.slice(0, op.colIndex + 1), `${hdr}_Part2`, ...row.slice(op.colIndex + 1)];
      }
      if (typeof val === 'string' && val.includes(delim)) {
        const idx = val.indexOf(delim);
        const p1 = val.slice(0, idx).trim();
        const p2 = val.slice(idx + delim.length).trim();
        affectedCount += 1;
        if (sampleChanges.length < 15) sampleChanges.push({ row: rIdx + 1, col: op.colIndex + 1, before: val, after: `${p1} | ${p2}` });
        return [...row.slice(0, op.colIndex), p1, p2, ...row.slice(op.colIndex + 1)];
      }
      return [...row.slice(0, op.colIndex + 1), null, ...row.slice(op.colIndex + 1)];
    });
    return {
      nextRows,
      affectedCount,
      summary: `Split column ${op.colIndex + 1} on "${delim}" across ${affectedCount} row(s).`,
      sampleChanges,
    };
  }

  // merge-columns
  const nextRows = rows.map((row, rIdx) => {
    const a = row[op.colA];
    const b = row[op.colB];
    if (rIdx === 0) {
      return [...row, op.newHeader || 'Merged'];
    }
    const merged = [a, b].filter((x) => x !== null && x !== undefined && x !== '').join(op.separator ?? ' ');
    if (merged) {
      affectedCount += 1;
      if (sampleChanges.length < 15) {
        sampleChanges.push({ row: rIdx + 1, col: row.length + 1, before: `${a ?? ''} + ${b ?? ''}`, after: merged });
      }
    }
    return [...row, merged || null];
  });
  return {
    nextRows,
    affectedCount,
    summary: `Merged columns ${op.colA + 1} and ${op.colB + 1} into "${op.newHeader || 'Merged'}" across ${affectedCount} row(s).`,
    sampleChanges,
  };
}
