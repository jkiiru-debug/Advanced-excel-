import React from 'react';
import { BarChart3, CheckCircle2, FilePlus2, FolderOpen, Sparkles } from 'lucide-react';
import { useApp } from '../contexts/AppContext';
import { SpreadsheetGrid } from '../components/SpreadsheetGrid';

export const EditorPage: React.FC = () => {
  const {
    activeWorkbook,
    setActiveWorkbook,
    createNewWorkbook,
    setActivePage,
    setFormulaLabPrefill,
    setAssistantPrefillQuestion,
  } = useApp();

  return (
    <div className="space-y-4">
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl px-5 py-3.5 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
        <div className="flex items-center gap-3 min-w-0">
          <input
            type="text"
            aria-label="Workbook Name"
            value={activeWorkbook.name}
            onChange={(e) => setActiveWorkbook({ ...activeWorkbook, name: e.target.value }, false)}
            className="font-display font-semibold text-base text-slate-900 dark:text-slate-100 bg-transparent border-b border-transparent hover:border-slate-300 dark:hover:border-slate-700 focus:border-emerald-600 focus:outline-none truncate max-w-sm"
          />
          <span className="text-xs text-slate-500 dark:text-slate-400 whitespace-nowrap">
            {activeWorkbook.folder} · v{activeWorkbook.versionCount}
          </span>
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={() => {
              setAssistantPrefillQuestion(
                `Analyze the active workbook "${activeWorkbook.name}" and build a verified summary analysis step by step.`,
              );
              setActivePage('assistant');
            }}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-emerald-600 text-white text-xs font-medium hover:bg-emerald-700"
          >
            <Sparkles className="w-3.5 h-3.5" />
            Step-by-Step Tutor
          </button>
          <button
            type="button"
            onClick={() => createNewWorkbook()}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800"
          >
            <FilePlus2 className="w-3.5 h-3.5" />
            New Blank
          </button>
          <button
            type="button"
            onClick={() => setActivePage('workbooks')}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800"
          >
            <FolderOpen className="w-3.5 h-3.5" />
            Switch Workbook
          </button>
          <button
            type="button"
            onClick={() => setActivePage('analytics')}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800"
          >
            <BarChart3 className="w-3.5 h-3.5" />
            Analytics
          </button>
          <button
            type="button"
            onClick={() => setActivePage('data-prep')}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800"
          >
            <CheckCircle2 className="w-3.5 h-3.5" />
            QA Audit
          </button>
        </div>
      </div>

      <SpreadsheetGrid
        workbook={activeWorkbook}
        onChangeWorkbook={(next, recordUndo) => setActiveWorkbook(next, recordUndo)}
        onOpenInFormulaLab={(formula) => {
          setFormulaLabPrefill(formula);
          setActivePage('formula-lab');
        }}
      />
    </div>
  );
};
