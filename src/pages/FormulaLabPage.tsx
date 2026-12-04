import React, { useEffect, useState } from 'react';
import { CheckCircle2, Copy, FunctionSquare, Loader2, Play } from 'lucide-react';
import { useApp } from '../contexts/AppContext';
import type { AIFormulaLabResult } from '../types/excel';
import { apiRequest } from '../utils/apiClient';
import {
  evaluateSingleFormulaWithContext,
  extractCellDependencies,
  validateFormulaSyntax,
} from '../utils/formulaEngine';

type LabMode = 'generate' | 'explain' | 'debug' | 'optimize' | 'translate-legacy' | 'translate-modern';

const MODERN_FUNCTIONS_REF = [
  { name: 'LET', syntax: '=LET(name, value, calculation)', desc: 'Bind intermediate calculation results to named variables inside a formula.' },
  { name: 'LAMBDA', syntax: '=LAMBDA(x, y, x*y)(4, 5)', desc: 'Define reusable custom functions without VBA.' },
  { name: 'XLOOKUP', syntax: '=XLOOKUP(key, lookup_range, return_range, [if_not_found])', desc: 'Modern replacement for VLOOKUP/HLOOKUP/INDEX-MATCH.' },
  { name: 'FILTER', syntax: '=FILTER(array, include, [if_empty])', desc: 'Dynamically spill rows matching boolean criteria.' },
  { name: 'GROUPBY', syntax: '=GROUPBY(row_fields, values, function)', desc: 'Formula-based pivot aggregation with dynamic spilling.' },
  { name: 'TEXTSPLIT', syntax: '=TEXTSPLIT(text, col_delimiter, [row_delimiter])', desc: 'Split delimited text across columns or rows.' },
];

export const FormulaLabPage: React.FC = () => {
  const { activeWorkbook, formulaLabPrefill, setFormulaLabPrefill, aiProvider, aiModel, incrementAiUsage } = useApp();

  const [mode, setMode] = useState<LabMode>('generate');
  const [input, setInput] = useState(
    'Calculate total revenue for Region "North America" where Amount exceeds 10,000, or return 0.',
  );
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState('');
  const [result, setResult] = useState<AIFormulaLabResult | null>(null);
  const [localTestFormula, setLocalTestFormula] = useState('=SUM(B2:B5)');
  const [copied, setCopied] = useState(false);

  useEffect(() => {
    if (formulaLabPrefill) {
      setInput(formulaLabPrefill);
      setLocalTestFormula(formulaLabPrefill);
      setMode('explain');
      setFormulaLabPrefill('');
    }
  }, [formulaLabPrefill, setFormulaLabPrefill]);

  const activeSheet = activeWorkbook.sheets.find((s) => s.name === activeWorkbook.activeSheet) || activeWorkbook.sheets[0];
  const sampleHeaders = (activeSheet.rows[0] || []).slice(0, 8).map((h) => String(h ?? ''));
  const sampleRows = activeSheet.rows.slice(1, 15).map((r) => r.slice(0, 8));

  const localSyntax = validateFormulaSyntax(localTestFormula);
  const localDeps = extractCellDependencies(localTestFormula);
  const localEval = evaluateSingleFormulaWithContext(localTestFormula, sampleHeaders, sampleRows);

  const handleAnalyze = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!input.trim()) return;
    setLoading(true);
    setError('');

    try {
      const sheetContext = `Active Sheet: ${activeSheet.name}\nHeaders: ${JSON.stringify(sampleHeaders)}\nFirst 5 Rows: ${JSON.stringify(sampleRows.slice(0, 5))}`;
      const apiRes = await apiRequest<Omit<AIFormulaLabResult, 'validationStatus'>>('/api/ai/formula-lab', {
        method: 'POST',
        body: {
          mode,
          input,
          sheetContext,
          provider: aiProvider,
          model: aiModel,
        },
      });

      const modernEval = evaluateSingleFormulaWithContext(apiRes.modernFormula, sampleHeaders, sampleRows);
      const legacyEval = evaluateSingleFormulaWithContext(apiRes.legacyFormula, sampleHeaders, sampleRows);

      const validationStatus: AIFormulaLabResult['validationStatus'] =
        modernEval.status === 'verified-engine' || legacyEval.status === 'verified-engine'
          ? 'verified-engine'
          : modernEval.status === 'syntax-checked'
            ? 'syntax-checked'
            : 'untested';

      const computedValue =
        modernEval.status === 'verified-engine'
          ? modernEval.computedValue
          : legacyEval.status === 'verified-engine'
            ? legacyEval.computedValue
            : undefined;

      setResult({
        ...apiRes,
        validationStatus,
        computedValue,
        engineError: modernEval.error || legacyEval.error,
      });
      setLocalTestFormula(apiRes.modernFormula);
      incrementAiUsage();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Formula Lab request failed.');
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className="space-y-6">
      <div className="grid grid-cols-1 xl:grid-cols-3 gap-6">
        <div className="xl:col-span-2 bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-6 space-y-5">
          <div>
            <h2 className="font-display text-lg font-semibold text-slate-900 dark:text-slate-100">
              AI Formula Engineering Lab
            </h2>
            <p className="text-sm text-slate-500 dark:text-slate-400">
              Generate, explain, debug, optimize, or convert between Excel 365 dynamic arrays and legacy Excel formulas.
            </p>
          </div>

          <div className="flex flex-wrap gap-1.5 p-1 bg-slate-100 dark:bg-slate-950 rounded-lg">
            {(
              [
                ['generate', 'Generate'],
                ['explain', 'Explain'],
                ['debug', 'Debug'],
                ['optimize', 'Optimize'],
                ['translate-legacy', 'To Legacy'],
                ['translate-modern', 'To Excel 365'],
              ] as [LabMode, string][]
            ).map(([id, label]) => (
              <button
                key={id}
                type="button"
                onClick={() => setMode(id)}
                className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                  mode === id
                    ? 'bg-white dark:bg-slate-800 text-slate-900 dark:text-slate-100 shadow-xs'
                    : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-100'
                }`}
              >
                {label}
              </button>
            ))}
          </div>

          <form onSubmit={handleAnalyze} className="space-y-3">
            <textarea
              rows={3}
              value={input}
              onChange={(e) => setInput(e.target.value)}
              placeholder="Enter an Excel formula (=XLOOKUP(...)) or describe the calculation..."
              className="w-full p-3 text-sm font-mono rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100 focus:outline-none focus:ring-2 focus:ring-emerald-600"
            />
            <div className="flex items-center justify-between gap-3">
              <span className="text-xs text-slate-500 dark:text-slate-400">
                Context: {activeSheet.name} ({sampleHeaders.filter(Boolean).length} headers)
              </span>
              <button
                type="submit"
                disabled={loading || !input.trim()}
                className="inline-flex items-center gap-2 px-4 py-2 rounded-lg bg-emerald-600 text-white text-sm font-medium hover:bg-emerald-700 disabled:opacity-50"
              >
                {loading ? <Loader2 className="w-4 h-4 animate-spin" /> : <FunctionSquare className="w-4 h-4" />}
                {loading ? 'Analyzing...' : 'Run Formula Lab'}
              </button>
            </div>
          </form>

          {error && (
            <div className="p-3 rounded-lg bg-rose-50 dark:bg-rose-950/30 border border-rose-200 dark:border-rose-900 text-xs text-rose-700 dark:text-rose-300">
              {error}
            </div>
          )}

          {result && (
            <div className="border-t border-slate-200 dark:border-slate-800 pt-5 space-y-4">
              <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                <div className="p-4 rounded-xl bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800 space-y-2">
                  <div className="flex items-center justify-between text-xs text-slate-500">
                    <span className="font-semibold text-slate-800 dark:text-slate-200">Modern Excel 365 Formula</span>
                    <button
                      type="button"
                      onClick={() => {
                        navigator.clipboard?.writeText(result.modernFormula);
                        setCopied(true);
                        setTimeout(() => setCopied(false), 1500);
                      }}
                      className="inline-flex items-center gap-1 text-emerald-600 dark:text-emerald-400 hover:underline"
                    >
                      <Copy className="w-3 h-3" />
                      {copied ? 'Copied' : 'Copy'}
                    </button>
                  </div>
                  <pre className="font-mono text-xs text-emerald-700 dark:text-emerald-300 whitespace-pre-wrap break-all">
                    {result.modernFormula}
                  </pre>
                </div>

                <div className="p-4 rounded-xl bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800 space-y-2">
                  <div className="text-xs font-semibold text-slate-800 dark:text-slate-200">
                    Legacy Compatible Fallback
                  </div>
                  <pre className="font-mono text-xs text-sky-700 dark:text-sky-300 whitespace-pre-wrap break-all">
                    {result.legacyFormula}
                  </pre>
                </div>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-3 gap-3 text-xs">
                <div className="p-3 rounded-lg border border-slate-200 dark:border-slate-800">
                  <div className="text-slate-500">Validation Status</div>
                  <div className="font-semibold text-slate-900 dark:text-slate-100 mt-0.5 flex items-center gap-1.5">
                    <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600" />
                    <span>{result.validationStatus}</span>
                  </div>
                </div>
                <div className="p-3 rounded-lg border border-slate-200 dark:border-slate-800">
                  <div className="text-slate-500">Compatibility</div>
                  <div className="font-medium text-slate-900 dark:text-slate-100 mt-0.5">{result.compatibility}</div>
                </div>
                <div className="p-3 rounded-lg border border-slate-200 dark:border-slate-800">
                  <div className="text-slate-500">Dependencies</div>
                  <div className="font-mono text-slate-900 dark:text-slate-100 mt-0.5 truncate">
                    {result.dependencies.join(', ') || 'None detected'}
                  </div>
                </div>
              </div>

              <div className="space-y-2 text-sm text-slate-600 dark:text-slate-400">
                <p>
                  <strong className="text-slate-900 dark:text-slate-100">Explanation:</strong> {result.explanation}
                </p>
                <p>
                  <strong className="text-slate-900 dark:text-slate-100">Expected Output:</strong> {result.expectedOutput}
                </p>
                {result.computedValue !== undefined && (
                  <p className="font-mono text-xs text-emerald-700 dark:text-emerald-300">
                    HyperFormula Evaluation on {activeSheet.name}: {String(result.computedValue)}
                  </p>
                )}
              </div>
            </div>
          )}
        </div>

        {/* Independent Local Sandbox Evaluator */}
        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-5 space-y-4">
          <div className="flex items-center gap-2">
            <Play className="w-4 h-4 text-emerald-600" />
            <h3 className="font-display font-semibold text-base text-slate-900 dark:text-slate-100">
              Live Engine Sandbox
            </h3>
          </div>
          <p className="text-xs text-slate-500 dark:text-slate-400">
            Test any formula directly against the active worksheet ({activeSheet.name}) using HyperFormula.
          </p>
          <input
            type="text"
            value={localTestFormula}
            onChange={(e) => setLocalTestFormula(e.target.value)}
            className="w-full px-3 py-2 font-mono text-xs rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
          />
          <div className="space-y-2 text-xs">
            <div className="flex justify-between py-1.5 border-b border-slate-100 dark:border-slate-800">
              <span className="text-slate-500">Syntax Check</span>
              <span className={localSyntax.valid ? 'text-emerald-600 font-medium' : 'text-rose-600 font-medium'}>
                {localSyntax.valid ? 'Valid' : localSyntax.error}
              </span>
            </div>
            <div className="flex justify-between py-1.5 border-b border-slate-100 dark:border-slate-800">
              <span className="text-slate-500">Engine Status</span>
              <span className="font-mono text-slate-800 dark:text-slate-200">{localEval.status}</span>
            </div>
            <div className="flex justify-between py-1.5 border-b border-slate-100 dark:border-slate-800">
              <span className="text-slate-500">Computed Result</span>
              <span className="font-mono font-semibold text-emerald-700 dark:text-emerald-300 tabular-nums">
                {localEval.computedValue !== null && localEval.computedValue !== undefined
                  ? String(localEval.computedValue)
                  : 'N/A'}
              </span>
            </div>
            <div className="py-1.5">
              <span className="text-slate-500 block mb-1">Cell Dependencies</span>
              <span className="font-mono text-slate-800 dark:text-slate-200">
                {localDeps.length > 0 ? localDeps.join(', ') : 'None'}
              </span>
            </div>
            {localEval.error && (
              <p className="text-amber-700 dark:text-amber-300 bg-amber-50 dark:bg-amber-950/30 p-2 rounded">
                {localEval.error}
              </p>
            )}
          </div>
        </div>
      </div>

      {/* Modern Excel Function Reference */}
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-6 space-y-4">
        <h3 className="font-display font-semibold text-base text-slate-900 dark:text-slate-100">
          Excel 365 & Dynamic Array Reference
        </h3>
        <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
          {MODERN_FUNCTIONS_REF.map((fn) => (
            <button
              key={fn.name}
              type="button"
              onClick={() => {
                setInput(`Explain and show an example of ${fn.syntax}`);
                setMode('explain');
              }}
              className="text-left p-4 rounded-xl border border-slate-200 dark:border-slate-800 hover:border-emerald-500/60 transition-colors space-y-1.5"
            >
              <div className="font-mono text-sm font-semibold text-emerald-700 dark:text-emerald-300">{fn.name}</div>
              <div className="font-mono text-[11px] text-slate-500 dark:text-slate-400 truncate">{fn.syntax}</div>
              <p className="text-xs text-slate-600 dark:text-slate-300">{fn.desc}</p>
            </button>
          ))}
        </div>
      </div>
    </div>
  );
};
