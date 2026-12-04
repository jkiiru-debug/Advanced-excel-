import React, { useEffect, useMemo, useState } from 'react';
import { CheckCircle2, Download, Eraser, Play, ShieldAlert } from 'lucide-react';
import { useApp } from '../contexts/AppContext';
import { runWorkbookQAAudit } from '../utils/formulaEngine';
import { previewDataPrep, type DataPrepOperation, type DataPrepPreviewResult } from '../utils/dataPrep';
import { exportWorkbookToXlsx } from '../utils/workbook';

export const DataPrepAndQAPage: React.FC = () => {
  const { activeWorkbook, setActiveWorkbook, addNotification } = useApp();
  const [tab, setTab] = useState<'prep' | 'qa'>('prep');

  const activeSheet = useMemo(
    () => activeWorkbook.sheets.find((s) => s.name === activeWorkbook.activeSheet) || activeWorkbook.sheets[0],
    [activeWorkbook],
  );

  // Data Prep controls
  const [opType, setOpType] = useState<DataPrepOperation['type']>('trim-whitespace');
  const [colIndex, setColIndex] = useState(0);
  const [colBIndex, setColBIndex] = useState(1);
  const [caseMode, setCaseMode] = useState<'upper' | 'lower' | 'title'>('title');
  const [fillStrategy, setFillStrategy] = useState<'zero' | 'na' | 'mean'>('zero');
  const [findVal, setFindVal] = useState('');
  const [replaceVal, setReplaceVal] = useState('');
  const [delimiter, setDelimiter] = useState(',');
  const [mergeHeader, setMergeHeader] = useState('Combined');
  const [preview, setPreview] = useState<DataPrepPreviewResult | null>(null);
  const [historyLog, setHistoryLog] = useState<string[]>([]);

  const headers = (activeSheet.rows[0] || []).map((h, i) => String(h ?? `Column ${i + 1}`));

  useEffect(() => {
    const maxIdx = Math.max(0, headers.length - 1);
    setColIndex((prev) => Math.min(Math.max(0, prev), maxIdx));
    setColBIndex((prev) => Math.min(Math.max(0, prev), maxIdx));
    setPreview(null);
  }, [activeWorkbook.id, activeSheet.name, headers.length]);

  const buildOperation = (): DataPrepOperation => {
    switch (opType) {
      case 'trim-whitespace':
        return { type: 'trim-whitespace' };
      case 'case-convert':
        return { type: 'case-convert', colIndex, mode: caseMode };
      case 'remove-duplicates':
        return { type: 'remove-duplicates' };
      case 'fill-missing':
        return { type: 'fill-missing', colIndex, strategy: fillStrategy };
      case 'normalize-dates':
        return { type: 'normalize-dates', colIndex };
      case 'find-replace':
        return { type: 'find-replace', find: findVal, replace: replaceVal };
      case 'split-column':
        return { type: 'split-column', colIndex, delimiter };
      case 'merge-columns':
        return { type: 'merge-columns', colA: colIndex, colB: colBIndex, separator: ' ', newHeader: mergeHeader };
    }
  };

  const handlePreview = () => {
    const res = previewDataPrep(activeSheet, buildOperation());
    setPreview(res);
  };

  const handleApplyTransformation = () => {
    if (!preview) return;
    const nextSheets = activeWorkbook.sheets.map((s) =>
      s.name === activeSheet.name ? { ...s, rows: preview.nextRows } : s,
    );
    setActiveWorkbook(
      { ...activeWorkbook, sheets: nextSheets, updatedAt: new Date().toISOString() },
      true,
    );
    setHistoryLog((prev) => [`${new Date().toLocaleTimeString()} — ${preview.summary}`, ...prev]);
    setPreview(null);
    addNotification({ title: 'Transformation Applied', message: preview.summary, type: 'success' });
  };

  // QA Audit
  const qaIssues = useMemo(() => runWorkbookQAAudit(activeWorkbook.sheets), [activeWorkbook.sheets]);
  const qaCounts = useMemo(() => {
    return {
      verified: qaIssues.filter((i) => i.status === 'verified').length,
      mismatches: qaIssues.filter((i) => i.status === 'mismatch' || i.status === 'syntax-error').length,
      warnings: qaIssues.filter((i) => i.status === 'warning').length,
      untested: qaIssues.filter((i) => i.status === 'untested').length,
    };
  }, [qaIssues]);

  return (
    <div className="space-y-6">
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-5 flex flex-wrap items-center justify-between gap-4">
        <div>
          <h2 className="font-display text-lg font-semibold text-slate-900 dark:text-slate-100">
            Data Cleaning & Independent QA Auditing
          </h2>
          <p className="text-xs text-slate-500 dark:text-slate-400">
            Preview non-destructive transformations on {activeSheet.name} or audit every formula across {activeWorkbook.name}.
          </p>
        </div>

        <div className="flex items-center gap-1 p-1 bg-slate-100 dark:bg-slate-950 rounded-lg">
          <button
            type="button"
            onClick={() => setTab('prep')}
            className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors ${
              tab === 'prep'
                ? 'bg-white dark:bg-slate-800 text-slate-900 dark:text-slate-100 shadow-xs'
                : 'text-slate-600 dark:text-slate-400'
            }`}
          >
            Data Preparation
          </button>
          <button
            type="button"
            onClick={() => setTab('qa')}
            className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors ${
              tab === 'qa'
                ? 'bg-white dark:bg-slate-800 text-slate-900 dark:text-slate-100 shadow-xs'
                : 'text-slate-600 dark:text-slate-400'
            }`}
          >
            QA Formula Audit ({qaIssues.length})
          </button>
        </div>
      </div>

      {tab === 'prep' ? (
        <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
          <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-5 space-y-4">
            <h3 className="font-display font-semibold text-base text-slate-900 dark:text-slate-100">
              Transformation Builder
            </h3>

            <div>
              <label className="block text-xs font-medium text-slate-600 dark:text-slate-400 mb-1">
                Operation
              </label>
              <select
                value={opType}
                onChange={(e) => {
                  setOpType(e.target.value as DataPrepOperation['type']);
                  setPreview(null);
                }}
                className="w-full px-3 py-2 text-xs rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
              >
                <option value="trim-whitespace">Trim Extra Whitespace</option>
                <option value="remove-duplicates">Remove Duplicate Rows</option>
                <option value="case-convert">Normalize Text Case</option>
                <option value="fill-missing">Fill Missing / Empty Cells</option>
                <option value="normalize-dates">Normalize Dates (ISO YYYY-MM-DD)</option>
                <option value="find-replace">Find & Replace</option>
                <option value="split-column">Split Column by Delimiter</option>
                <option value="merge-columns">Merge Two Columns</option>
              </select>
            </div>

            {(['case-convert', 'fill-missing', 'normalize-dates', 'split-column', 'merge-columns'].includes(opType)) && (
              <div>
                <label className="block text-xs font-medium text-slate-600 dark:text-slate-400 mb-1">
                  Target Column
                </label>
                <select
                  value={colIndex}
                  onChange={(e) => setColIndex(Number(e.target.value))}
                  className="w-full px-3 py-2 text-xs rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
                >
                  {headers.map((h, i) => (
                    <option key={i} value={i}>
                      Col {i + 1}: {h}
                    </option>
                  ))}
                </select>
              </div>
            )}

            {opType === 'case-convert' && (
              <select
                value={caseMode}
                onChange={(e) => setCaseMode(e.target.value as 'upper' | 'lower' | 'title')}
                className="w-full px-3 py-2 text-xs rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
              >
                <option value="title">Title Case</option>
                <option value="upper">UPPERCASE</option>
                <option value="lower">lowercase</option>
              </select>
            )}

            {opType === 'fill-missing' && (
              <select
                value={fillStrategy}
                onChange={(e) => setFillStrategy(e.target.value as 'zero' | 'na' | 'mean')}
                className="w-full px-3 py-2 text-xs rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
              >
                <option value="zero">Fill with 0</option>
                <option value="na">Fill with "N/A"</option>
                <option value="mean">Fill with Column Mean</option>
              </select>
            )}

            {opType === 'find-replace' && (
              <div className="space-y-2">
                <input
                  type="text"
                  value={findVal}
                  onChange={(e) => setFindVal(e.target.value)}
                  placeholder="Find text..."
                  className="w-full px-3 py-2 text-xs rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
                />
                <input
                  type="text"
                  value={replaceVal}
                  onChange={(e) => setReplaceVal(e.target.value)}
                  placeholder="Replace with..."
                  className="w-full px-3 py-2 text-xs rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
                />
              </div>
            )}

            {opType === 'split-column' && (
              <input
                type="text"
                value={delimiter}
                onChange={(e) => setDelimiter(e.target.value)}
                placeholder="Delimiter (e.g. , or -)"
                className="w-full px-3 py-2 text-xs rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
              />
            )}

            {opType === 'merge-columns' && (
              <div className="space-y-2">
                <select
                  value={colBIndex}
                  onChange={(e) => setColBIndex(Number(e.target.value))}
                  className="w-full px-3 py-2 text-xs rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
                >
                  {headers.map((h, i) => (
                    <option key={i} value={i}>
                      Second Col {i + 1}: {h}
                    </option>
                  ))}
                </select>
                <input
                  type="text"
                  value={mergeHeader}
                  onChange={(e) => setMergeHeader(e.target.value)}
                  placeholder="Merged Column Header"
                  className="w-full px-3 py-2 text-xs rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
                />
              </div>
            )}

            <div className="flex items-center gap-2 pt-2">
              <button
                type="button"
                onClick={handlePreview}
                className="flex-1 inline-flex items-center justify-center gap-1.5 px-3 py-2 rounded-lg bg-slate-900 dark:bg-slate-100 text-white dark:text-slate-900 text-xs font-medium hover:opacity-90"
              >
                <Play className="w-3.5 h-3.5" />
                Preview Changes
              </button>
              {preview && preview.affectedCount > 0 && (
                <button
                  type="button"
                  onClick={handleApplyTransformation}
                  className="flex-1 inline-flex items-center justify-center gap-1.5 px-3 py-2 rounded-lg bg-emerald-600 text-white text-xs font-medium hover:bg-emerald-700"
                >
                  <Eraser className="w-3.5 h-3.5" />
                  Apply ({preview.affectedCount})
                </button>
              )}
            </div>
          </div>

          <div className="lg:col-span-2 bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-5 space-y-4">
            <h3 className="font-display font-semibold text-base text-slate-900 dark:text-slate-100">
              Non-Destructive Preview Diff
            </h3>

            {!preview ? (
              <div className="py-12 text-center text-sm text-slate-500 dark:text-slate-400">
                Select a cleaning operation and click "Preview Changes" to inspect affected cells before mutating the worksheet.
              </div>
            ) : (
              <div className="space-y-4">
                <div className="p-3 rounded-lg bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800 text-xs font-medium text-slate-800 dark:text-slate-200">
                  {preview.summary}
                </div>
                {preview.sampleChanges.length > 0 && (
                  <div className="overflow-x-auto">
                    <table className="w-full text-left text-xs font-mono">
                      <thead className="border-b border-slate-200 dark:border-slate-800 text-slate-500">
                        <tr>
                          <th className="py-2 px-3">Row</th>
                          <th className="py-2 px-3">Col</th>
                          <th className="py-2 px-3">Before</th>
                          <th className="py-2 px-3">After</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                        {preview.sampleChanges.map((ch, i) => (
                          <tr key={i}>
                            <td className="py-2 px-3 tabular-nums">{ch.row}</td>
                            <td className="py-2 px-3 tabular-nums">{ch.col}</td>
                            <td className="py-2 px-3 text-rose-600 dark:text-rose-400">{String(ch.before)}</td>
                            <td className="py-2 px-3 text-emerald-600 dark:text-emerald-400">{String(ch.after)}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            )}

            {historyLog.length > 0 && (
              <div className="pt-4 border-t border-slate-200 dark:border-slate-800 space-y-1.5">
                <div className="text-xs font-semibold text-slate-700 dark:text-slate-300">Transformation History</div>
                {historyLog.map((item, idx) => (
                  <div key={idx} className="text-xs font-mono text-slate-500 dark:text-slate-400">
                    {item}
                  </div>
                ))}
              </div>
            )}
          </div>
        </div>
      ) : (
        <div className="space-y-4">
          <div className="grid grid-cols-2 md:grid-cols-4 gap-4">
            <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-4">
              <div className="text-xs text-slate-500">Engine Verified</div>
              <div className="text-2xl font-bold font-mono tabular-nums text-emerald-600 mt-1">{qaCounts.verified}</div>
            </div>
            <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-4">
              <div className="text-xs text-slate-500">Errors / Mismatches</div>
              <div className="text-2xl font-bold font-mono tabular-nums text-rose-600 mt-1">{qaCounts.mismatches}</div>
            </div>
            <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-4">
              <div className="text-xs text-slate-500">Pattern Warnings</div>
              <div className="text-2xl font-bold font-mono tabular-nums text-amber-600 mt-1">{qaCounts.warnings}</div>
            </div>
            <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-4">
              <div className="text-xs text-slate-500">Untested (Excel 365 Only)</div>
              <div className="text-2xl font-bold font-mono tabular-nums text-slate-700 dark:text-slate-300 mt-1">{qaCounts.untested}</div>
            </div>
          </div>

          <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl overflow-hidden">
            <div className="px-5 py-4 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between">
              <h3 className="font-display font-semibold text-base text-slate-900 dark:text-slate-100">
                QA Audit Report ({activeWorkbook.name})
              </h3>
              <button
                type="button"
                onClick={() => exportWorkbookToXlsx(activeWorkbook, { includeQaAudit: qaIssues })}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-emerald-600 text-white text-xs font-medium hover:bg-emerald-700"
              >
                <Download className="w-3.5 h-3.5" />
                Export Workbook + QA_Audit Sheet
              </button>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full text-left text-xs">
                <thead className="bg-slate-50 dark:bg-slate-950/60 text-slate-500 border-b border-slate-200 dark:border-slate-800">
                  <tr>
                    <th className="py-2.5 px-4">Test ID</th>
                    <th className="py-2.5 px-3">Sheet / Cell</th>
                    <th className="py-2.5 px-3">Formula</th>
                    <th className="py-2.5 px-3">Actual</th>
                    <th className="py-2.5 px-3">Status</th>
                    <th className="py-2.5 px-4">Audit Description & Correction</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                  {qaIssues.length === 0 ? (
                    <tr>
                      <td colSpan={6} className="py-8 text-center text-slate-500">
                        No formulas found in active workbook.
                      </td>
                    </tr>
                  ) : (
                    qaIssues.map((issue) => (
                      <tr key={issue.testId} className="hover:bg-slate-50 dark:hover:bg-slate-800/40">
                        <td className="py-2.5 px-4 font-mono tabular-nums">{issue.testId}</td>
                        <td className="py-2.5 px-3 font-mono">
                          {issue.sheet}!{issue.cellRef}
                        </td>
                        <td className="py-2.5 px-3 font-mono text-slate-700 dark:text-slate-300 max-w-xs truncate">
                          {issue.formula}
                        </td>
                        <td className="py-2.5 px-3 font-mono tabular-nums">{issue.actualResult}</td>
                        <td className="py-2.5 px-3">
                          <span
                            className={`inline-flex items-center gap-1 font-medium ${
                              issue.status === 'verified'
                                ? 'text-emerald-600 dark:text-emerald-400'
                                : issue.status === 'warning' || issue.status === 'untested'
                                  ? 'text-amber-600 dark:text-amber-400'
                                  : 'text-rose-600 dark:text-rose-400'
                            }`}
                          >
                            {issue.status === 'verified' ? (
                              <CheckCircle2 className="w-3.5 h-3.5" />
                            ) : (
                              <ShieldAlert className="w-3.5 h-3.5" />
                            )}
                            {issue.status}
                          </span>
                        </td>
                        <td className="py-2.5 px-4 text-slate-600 dark:text-slate-400">
                          <div>{issue.errorDescription}</div>
                          {issue.status !== 'verified' && (
                            <div className="text-[11px] text-slate-500 mt-0.5">{issue.suggestedCorrection}</div>
                          )}
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
