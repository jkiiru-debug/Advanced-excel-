import React, { useState } from 'react';
import { BookOpen, Download, FileSpreadsheet } from 'lucide-react';
import { useApp } from '../contexts/AppContext';
import { WORKBOOK_PRESETS } from '../utils/presets';
import { exportWorkbookToXlsx } from '../utils/workbook';

export const TemplatesPage: React.FC = () => {
  const { setActiveWorkbook, setActivePage, user, activeWorkspace, addNotification } = useApp();
  const [selectedCategory, setSelectedCategory] = useState<string>('All');

  const categories = ['All', ...Array.from(new Set(WORKBOOK_PRESETS.map((p) => p.category)))];
  const filtered =
    selectedCategory === 'All'
      ? WORKBOOK_PRESETS
      : WORKBOOK_PRESETS.filter((p) => p.category === selectedCategory);

  return (
    <div className="space-y-6">
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-5 flex flex-wrap items-center justify-between gap-4">
        <div>
          <h2 className="font-display text-lg font-semibold text-slate-900 dark:text-slate-100">
            Enterprise Spreadsheet Templates
          </h2>
          <p className="text-xs text-slate-500 dark:text-slate-400">
            Production-ready multi-sheet models pre-wired with verified Excel formulas.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-1 p-1 bg-slate-100 dark:bg-slate-950 rounded-lg">
          {categories.map((cat) => (
            <button
              key={cat}
              type="button"
              onClick={() => setSelectedCategory(cat)}
              className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                selectedCategory === cat
                  ? 'bg-white dark:bg-slate-800 text-slate-900 dark:text-slate-100 shadow-xs'
                  : 'text-slate-600 dark:text-slate-400'
              }`}
            >
              {cat}
            </button>
          ))}
        </div>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-5">
        {filtered.map((preset) => (
          <div
            key={preset.id}
            className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-5 flex flex-col justify-between gap-4"
          >
            <div className="space-y-2">
              <div className="text-xs text-slate-500 dark:text-slate-400 flex items-center gap-2">
                <span>{preset.category}</span>
                <span aria-hidden="true">·</span>
                <span>{preset.sheetCount} sheet(s)</span>
                <span aria-hidden="true">·</span>
                <span>{preset.formulaCount} formulas</span>
              </div>
              <h3 className="font-display font-semibold text-base text-slate-900 dark:text-slate-100">
                {preset.name}
              </h3>
              <p className="text-xs text-slate-600 dark:text-slate-400 leading-relaxed">
                {preset.description}
              </p>
            </div>

            <div className="flex items-center gap-2 pt-3 border-t border-slate-100 dark:border-slate-800">
              <button
                type="button"
                onClick={() => {
                  const wb = preset.buildWorkbook(user?.uid || 'local_user', activeWorkspace.id);
                  setActiveWorkbook(wb, false);
                  setActivePage('editor');
                  addNotification({
                    title: 'Template Opened',
                    message: `Loaded "${preset.name}".`,
                    type: 'success',
                  });
                }}
                className="flex-1 inline-flex items-center justify-center gap-1.5 px-3 py-2 rounded-lg bg-emerald-600 text-white text-xs font-medium hover:bg-emerald-700"
              >
                <FileSpreadsheet className="w-3.5 h-3.5" />
                Use Template
              </button>
              <button
                type="button"
                onClick={() => {
                  const wb = preset.buildWorkbook(user?.uid || 'local_user', activeWorkspace.id);
                  exportWorkbookToXlsx(wb);
                }}
                className="inline-flex items-center justify-center gap-1.5 px-3 py-2 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800"
                title="Download .xlsx"
              >
                <Download className="w-3.5 h-3.5" />
                .xlsx
              </button>
            </div>
          </div>
        ))}
      </div>
    </div>
  );
};
