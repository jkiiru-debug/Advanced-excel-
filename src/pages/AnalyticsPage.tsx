import React, { useEffect, useMemo, useRef, useState } from 'react';
import { BarChart3, Bot, Download, Loader2, Upload } from 'lucide-react';
import { useApp } from '../contexts/AppContext';
import { AnalyticsCharts, type ChartKind } from '../components/AnalyticsCharts';
import { analyzeSheet, buildChartSeries } from '../utils/analytics';
import { apiRequest } from '../utils/apiClient';
import { parseWorkbookFile, sanitizeCsvCell } from '../utils/workbook';

interface AIInsightsResponse {
  executiveSummary: string;
  keyDrivers: string[];
  anomaliesAndRisks: string[];
  forecastCommentary: string;
  recommendedNextSteps: string[];
}

export const AnalyticsPage: React.FC = () => {
  const { activeWorkbook, setActiveWorkbook, aiProvider, aiModel, incrementAiUsage, addNotification } = useApp();

  const [selectedSheetName, setSelectedSheetName] = useState(activeWorkbook.activeSheet);
  const sheet = useMemo(
    () => activeWorkbook.sheets.find((s) => s.name === selectedSheetName) || activeWorkbook.sheets[0],
    [activeWorkbook, selectedSheetName],
  );

  const report = useMemo(() => analyzeSheet(sheet), [sheet]);

  const numericCols = report.columns.filter((c) => c.detectedType === 'numeric');
  const labelCols = report.columns.filter((c) => c.detectedType !== 'numeric');

  const [chartType, setChartType] = useState<ChartKind>('bar');
  const [labelColIdx, setLabelColIdx] = useState<number>(labelCols[0]?.colIndex ?? 0);
  const [valueColIdx, setValueColIdx] = useState<number>(numericCols[0]?.colIndex ?? Math.min(1, report.colCount - 1));
  const [searchFilter, setSearchFilter] = useState('');

  const [aiInsights, setAiInsights] = useState<AIInsightsResponse | null>(null);
  const [loadingAi, setLoadingAi] = useState(false);
  const [aiError, setAiError] = useState('');

  const svgRef = useRef<SVGSVGElement | null>(null);
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    if (!activeWorkbook.sheets.some((s) => s.name === selectedSheetName)) {
      setSelectedSheetName(activeWorkbook.activeSheet || activeWorkbook.sheets[0]?.name || '');
    }
  }, [activeWorkbook.id, activeWorkbook.activeSheet, activeWorkbook.sheets, selectedSheetName]);

  useEffect(() => {
    const maxIdx = Math.max(0, report.columns.length - 1);
    const defaultLabel = labelCols[0]?.colIndex ?? 0;
    const defaultVal = numericCols[0]?.colIndex ?? Math.min(1, maxIdx);
    setLabelColIdx((prev) => (prev >= 0 && prev <= maxIdx ? prev : defaultLabel));
    setValueColIdx((prev) => (prev >= 0 && prev <= maxIdx ? prev : defaultVal));
  }, [sheet.name, report.columns.length, labelCols, numericCols]);

  const chartPoints = useMemo(() => {
    const raw = buildChartSeries(report, labelColIdx, valueColIdx, 24);
    const q = searchFilter.trim().toLowerCase();
    return q ? raw.filter((p) => p.label.toLowerCase().includes(q)) : raw;
  }, [report, labelColIdx, valueColIdx, searchFilter]);

  const activeNumericStat = report.columns.find((c) => c.colIndex === valueColIdx);

  const handleUploadSpreadsheet = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      if (file.size > 15 * 1024 * 1024) {
        addNotification({ title: 'Upload Rejected', message: 'File exceeds 15 MB limit.', type: 'error' });
        return;
      }
      const buffer = await file.arrayBuffer();
      const parsed = parseWorkbookFile(file.name, buffer);
      setActiveWorkbook(parsed, true);
      setSelectedSheetName(parsed.sheets[0].name);
      addNotification({ title: 'Analytics Loaded', message: `Loaded "${parsed.name}" for analysis.`, type: 'success' });
    } catch (err) {
      addNotification({
        title: 'Import Failed',
        message: err instanceof Error ? err.message : 'Unable to parse uploaded spreadsheet.',
        type: 'error',
      });
    } finally {
      e.target.value = '';
    }
  };

  const handleExportSvg = () => {
    if (!svgRef.current) return;
    const serializer = new XMLSerializer();
    const source = serializer.serializeToString(svgRef.current);
    const blob = new Blob([source], { type: 'image/svg+xml;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${sheet.name}_chart.svg`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const handleExportStatsCsv = () => {
    const headers = ['Column', 'Type', 'Missing', 'Unique', 'Sum', 'Mean', 'Median', 'Min', 'Max', 'StdDev', 'Outliers'];
    const lines = [
      headers.map(sanitizeCsvCell).join(','),
      ...report.columns.map((c) =>
        [
          c.header,
          c.detectedType,
          c.missingCount,
          c.uniqueCount,
          c.sum ?? '',
          c.mean ?? '',
          c.median ?? '',
          c.min ?? '',
          c.max ?? '',
          c.stdDev ?? '',
          c.outlierCount ?? '',
        ]
          .map(sanitizeCsvCell)
          .join(','),
      ),
    ];
    const blob = new Blob([lines.join('\n')], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${sheet.name}_statistics.csv`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const handleGenerateAiInsights = async () => {
    setLoadingAi(true);
    setAiError('');
    try {
      const compactSummary = {
        workbook: activeWorkbook.name,
        sheet: sheet.name,
        rowCount: report.rowCount,
        completenessPct: report.completenessPct,
        duplicateRowCount: report.duplicateRowCount,
        columns: report.columns.slice(0, 12).map((c) => ({
          header: c.header,
          type: c.detectedType,
          sum: c.sum,
          mean: c.mean,
          median: c.median,
          min: c.min,
          max: c.max,
          outliers: c.outlierCount,
          trendSlope: c.trendSlope,
          forecastNext3: c.forecastNext3,
          topCategories: c.topCategories?.slice(0, 4),
        })),
      };

      const res = await apiRequest<AIInsightsResponse>('/api/ai/analytics-insights', {
        method: 'POST',
        body: { statsSummary: compactSummary, provider: aiProvider, model: aiModel },
      });
      setAiInsights(res);
      incrementAiUsage();
    } catch (err) {
      setAiError(err instanceof Error ? err.message : 'Failed to generate AI commentary.');
    } finally {
      setLoadingAi(false);
    }
  };

  return (
    <div className="space-y-6">
      {/* Header & Controls */}
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-5 flex flex-wrap items-center justify-between gap-4">
        <div>
          <h2 className="font-display text-lg font-semibold text-slate-900 dark:text-slate-100">
            Data Analytics & Visualization Centre
          </h2>
          <p className="text-xs text-slate-500 dark:text-slate-400">
            Deterministic statistical profiling & interactive charts computed from {activeWorkbook.name}.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <select
            aria-label="Select worksheet"
            value={sheet.name}
            onChange={(e) => setSelectedSheetName(e.target.value)}
            className="text-xs px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-800 dark:text-slate-200"
          >
            {activeWorkbook.sheets.map((s) => (
              <option key={s.id} value={s.name}>
                {s.name}
              </option>
            ))}
          </select>

          <input ref={fileInputRef} type="file" accept=".xlsx,.xls,.csv" onChange={handleUploadSpreadsheet} className="hidden" />
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800"
          >
            <Upload className="w-3.5 h-3.5" />
            Upload Data
          </button>
          <button
            type="button"
            onClick={handleExportStatsCsv}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800"
          >
            <Download className="w-3.5 h-3.5" />
            Export Stats CSV
          </button>
        </div>
      </div>

      {/* Calculated KPI Strip */}
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-4">
          <div className="text-xs text-slate-500">Data Rows (Calculated)</div>
          <div className="text-xl font-bold font-mono tabular-nums text-slate-900 dark:text-slate-100 mt-1">
            {report.rowCount.toLocaleString()}
          </div>
          <div className="text-xs text-slate-500 mt-0.5">{report.colCount} columns</div>
        </div>
        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-4">
          <div className="text-xs text-slate-500">Data Completeness</div>
          <div className="text-xl font-bold font-mono tabular-nums text-emerald-700 dark:text-emerald-300 mt-1">
            {report.completenessPct}%
          </div>
          <div className="text-xs text-slate-500 mt-0.5">{report.missingCells} missing cell(s)</div>
        </div>
        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-4">
          <div className="text-xs text-slate-500">Duplicate Rows</div>
          <div className="text-xl font-bold font-mono tabular-nums text-slate-900 dark:text-slate-100 mt-1">
            {report.duplicateRowCount}
          </div>
          <div className="text-xs text-slate-500 mt-0.5">Exact row matches</div>
        </div>
        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-4">
          <div className="text-xs text-slate-500">
            {activeNumericStat ? `${activeNumericStat.header} Sum` : 'Numeric Metric'}
          </div>
          <div className="text-xl font-bold font-mono tabular-nums text-slate-900 dark:text-slate-100 mt-1">
            {activeNumericStat?.sum !== undefined ? activeNumericStat.sum.toLocaleString() : 'N/A'}
          </div>
          <div className="text-xs text-slate-500 mt-0.5">
            {activeNumericStat?.mean !== undefined ? `Mean: ${activeNumericStat.mean.toLocaleString()}` : 'Select numeric column'}
          </div>
        </div>
      </div>

      {/* Interactive Chart Builder */}
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-6 space-y-5">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="flex flex-wrap items-center gap-1 p-1 bg-slate-100 dark:bg-slate-950 rounded-lg">
            {(['bar', 'line', 'area', 'pie', 'doughnut', 'scatter', 'histogram'] as ChartKind[]).map((kind) => (
              <button
                key={kind}
                type="button"
                onClick={() => setChartType(kind)}
                className={`px-3 py-1 text-xs font-medium rounded-md capitalize transition-colors ${
                  chartType === kind
                    ? 'bg-white dark:bg-slate-800 text-slate-900 dark:text-slate-100 shadow-xs'
                    : 'text-slate-600 dark:text-slate-400'
                }`}
              >
                {kind}
              </button>
            ))}
          </div>

          <div className="flex flex-wrap items-center gap-2 text-xs">
            <select
              aria-label="Label Column"
              value={labelColIdx}
              onChange={(e) => setLabelColIdx(Number(e.target.value))}
              className="px-2.5 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-800 dark:text-slate-200"
            >
              {report.columns.map((c) => (
                <option key={c.colIndex} value={c.colIndex}>
                  X: {c.header}
                </option>
              ))}
            </select>

            <select
              aria-label="Value Column"
              value={valueColIdx}
              onChange={(e) => setValueColIdx(Number(e.target.value))}
              className="px-2.5 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-800 dark:text-slate-200"
            >
              {report.columns.map((c) => (
                <option key={c.colIndex} value={c.colIndex}>
                  Y: {c.header}
                </option>
              ))}
            </select>

            <input
              type="text"
              value={searchFilter}
              onChange={(e) => setSearchFilter(e.target.value)}
              placeholder="Filter labels..."
              className="px-2.5 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-800 dark:text-slate-200 w-32"
            />

            <button
              type="button"
              onClick={handleExportSvg}
              className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-200"
            >
              <Download className="w-3.5 h-3.5" />
              SVG
            </button>
          </div>
        </div>

        <AnalyticsCharts
          chartType={chartType}
          title={`${sheet.name} - ${activeNumericStat?.header || 'Series'}`}
          points={chartPoints}
          svgRef={svgRef}
        />

        {activeNumericStat?.forecastNext3 && activeNumericStat.forecastNext3.length > 0 && (
          <div className="pt-3 border-t border-slate-200 dark:border-slate-800 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600 dark:text-slate-400">
            <span>
              Calculated OLS Linear Trend Projection (next 3 periods for {activeNumericStat.header}):
            </span>
            <span className="font-mono font-semibold text-sky-700 dark:text-sky-300 tabular-nums">
              {activeNumericStat.forecastNext3.map((n) => n.toLocaleString()).join(' -> ')} (slope: {activeNumericStat.trendSlope})
            </span>
          </div>
        )}
      </div>

      {/* Column Descriptive Statistics Table */}
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl overflow-hidden">
        <div className="px-5 py-4 border-b border-slate-200 dark:border-slate-800 flex items-center gap-2">
          <BarChart3 className="w-4 h-4 text-emerald-600" />
          <h3 className="font-display font-semibold text-base text-slate-900 dark:text-slate-100">
            Calculated Descriptive Statistics
          </h3>
        </div>
        <div className="overflow-x-auto">
          <table className="w-full text-left text-xs">
            <thead className="bg-slate-50 dark:bg-slate-950/60 text-slate-500 dark:text-slate-400 border-b border-slate-200 dark:border-slate-800">
              <tr>
                <th className="py-2.5 px-4 font-medium">Column</th>
                <th className="py-2.5 px-3 font-medium">Type</th>
                <th className="py-2.5 px-3 font-medium text-right">Missing</th>
                <th className="py-2.5 px-3 font-medium text-right">Sum</th>
                <th className="py-2.5 px-3 font-medium text-right">Mean</th>
                <th className="py-2.5 px-3 font-medium text-right">Median</th>
                <th className="py-2.5 px-3 font-medium text-right">Min</th>
                <th className="py-2.5 px-3 font-medium text-right">Max</th>
                <th className="py-2.5 px-4 font-medium text-right">Outliers (IQR)</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 dark:divide-slate-800 font-mono tabular-nums">
              {report.columns.map((c) => (
                <tr key={c.colIndex} className="hover:bg-slate-50 dark:hover:bg-slate-800/40">
                  <td className="py-2.5 px-4 font-sans font-medium text-slate-900 dark:text-slate-100">{c.header}</td>
                  <td className="py-2.5 px-3 font-sans capitalize text-slate-500">{c.detectedType}</td>
                  <td className="py-2.5 px-3 text-right text-slate-600 dark:text-slate-300">{c.missingCount}</td>
                  <td className="py-2.5 px-3 text-right text-slate-800 dark:text-slate-200">{c.sum !== undefined ? c.sum.toLocaleString() : '—'}</td>
                  <td className="py-2.5 px-3 text-right text-slate-800 dark:text-slate-200">{c.mean !== undefined ? c.mean.toLocaleString() : '—'}</td>
                  <td className="py-2.5 px-3 text-right text-slate-800 dark:text-slate-200">{c.median !== undefined ? c.median.toLocaleString() : '—'}</td>
                  <td className="py-2.5 px-3 text-right text-slate-600 dark:text-slate-300">{c.min !== undefined ? c.min.toLocaleString() : '—'}</td>
                  <td className="py-2.5 px-3 text-right text-slate-600 dark:text-slate-300">{c.max !== undefined ? c.max.toLocaleString() : '—'}</td>
                  <td className="py-2.5 px-4 text-right text-slate-600 dark:text-slate-300">{c.outlierCount !== undefined ? c.outlierCount : '—'}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>

      {/* Clearly Separated AI Interpretation & Forecast Section */}
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-6 space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <h3 className="font-display font-semibold text-base text-slate-900 dark:text-slate-100">
              AI Executive Interpretation & Forecast Commentary
            </h3>
            <p className="text-xs text-slate-500 dark:text-slate-400">
              Generated separately from the calculated statistics above; clearly distinguished as AI commentary.
            </p>
          </div>
          <button
            type="button"
            onClick={handleGenerateAiInsights}
            disabled={loadingAi}
            className="inline-flex items-center gap-2 px-4 py-2 rounded-lg bg-emerald-600 text-white text-xs font-medium hover:bg-emerald-700 disabled:opacity-50"
          >
            {loadingAi ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <Bot className="w-3.5 h-3.5" />}
            {loadingAi ? 'Interpreting...' : 'Generate AI Insights'}
          </button>
        </div>

        {aiError && (
          <div className="p-3 rounded-lg bg-rose-50 dark:bg-rose-950/30 border border-rose-200 dark:border-rose-900 text-xs text-rose-700 dark:text-rose-300">
            {aiError}
          </div>
        )}

        {aiInsights && (
          <div className="grid grid-cols-1 lg:grid-cols-2 gap-5 pt-2 border-t border-slate-200 dark:border-slate-800 text-sm">
            <div className="space-y-3">
              <div>
                <div className="text-xs font-semibold text-slate-500 mb-1">AI Executive Summary</div>
                <p className="text-slate-700 dark:text-slate-300">{aiInsights.executiveSummary}</p>
              </div>
              <div>
                <div className="text-xs font-semibold text-slate-500 mb-1">AI Forecast Commentary</div>
                <p className="text-slate-700 dark:text-slate-300">{aiInsights.forecastCommentary}</p>
              </div>
            </div>
            <div className="space-y-3">
              <div>
                <div className="text-xs font-semibold text-slate-500 mb-1">Key Drivers</div>
                <ul className="list-disc pl-5 text-xs text-slate-600 dark:text-slate-400 space-y-1">
                  {aiInsights.keyDrivers.map((d, i) => <li key={i}>{d}</li>)}
                </ul>
              </div>
              <div>
                <div className="text-xs font-semibold text-slate-500 mb-1">Anomalies & Next Steps</div>
                <ul className="list-disc pl-5 text-xs text-slate-600 dark:text-slate-400 space-y-1">
                  {aiInsights.anomaliesAndRisks.map((d, i) => <li key={i}>{d}</li>)}
                  {aiInsights.recommendedNextSteps.map((d, i) => <li key={`n${i}`}>{d}</li>)}
                </ul>
              </div>
            </div>
          </div>
        )}
      </div>
    </div>
  );
};
