import React, { useState } from 'react';
import { Terminal, Trash2 } from 'lucide-react';
import type { ExecutionLogEntry } from '../types/excel';

interface ExecutionConsoleProps {
  logs: ExecutionLogEntry[];
  onClear?: () => void;
  onSelectCell?: (sheetName: string, cellRef: string) => void;
  maxHeightClass?: string;
}

export const ExecutionConsole: React.FC<ExecutionConsoleProps> = ({
  logs,
  onClear,
  onSelectCell,
  maxHeightClass = 'max-h-72',
}) => {
  const [filterLevel, setFilterLevel] = useState<'all' | ExecutionLogEntry['level']>('all');

  const filtered = filterLevel === 'all' ? logs : logs.filter((l) => l.level === filterLevel);

  return (
    <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl overflow-hidden">
      <div className="px-4 py-2.5 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between gap-3 bg-slate-50 dark:bg-slate-950/60">
        <div className="flex items-center gap-2 text-xs font-semibold text-slate-800 dark:text-slate-200">
          <Terminal className="w-4 h-4 text-emerald-600 dark:text-emerald-400" />
          <span>Execution Console</span>
          <span className="text-slate-400 font-mono tabular-nums">({filtered.length})</span>
        </div>

        <div className="flex items-center gap-2">
          <div className="flex items-center gap-1 p-0.5 bg-slate-200/70 dark:bg-slate-800 rounded-md">
            {(['all', 'success', 'info', 'warn', 'error'] as const).map((lvl) => (
              <button
                key={lvl}
                type="button"
                onClick={() => setFilterLevel(lvl)}
                className={`px-2 py-0.5 text-[11px] font-medium rounded capitalize transition-colors ${
                  filterLevel === lvl
                    ? 'bg-white dark:bg-slate-900 text-slate-900 dark:text-slate-100'
                    : 'text-slate-600 dark:text-slate-400'
                }`}
              >
                {lvl}
              </button>
            ))}
          </div>

          {onClear && (
            <button
              type="button"
              onClick={onClear}
              title="Clear console logs"
              className="p-1 rounded text-slate-400 hover:text-slate-700 dark:hover:text-slate-200"
            >
              <Trash2 className="w-3.5 h-3.5" />
            </button>
          )}
        </div>
      </div>

      <div className={`${maxHeightClass} overflow-y-auto divide-y divide-slate-100 dark:divide-slate-800/70 font-mono text-xs`}>
        {filtered.length === 0 ? (
          <div className="p-6 text-center text-slate-400">No execution events recorded yet.</div>
        ) : (
          filtered.map((entry) => {
            const clickable = Boolean(onSelectCell && entry.sheetName && entry.cellRef);
            return (
              <div
                key={entry.id}
                onClick={() => {
                  if (clickable && entry.sheetName && entry.cellRef) {
                    onSelectCell?.(entry.sheetName, entry.cellRef);
                  }
                }}
                className={`px-4 py-2 flex items-start justify-between gap-3 hover:bg-slate-50 dark:hover:bg-slate-800/40 ${
                  clickable ? 'cursor-pointer' : ''
                }`}
              >
                <div className="min-w-0 flex-1 space-y-0.5">
                  <div className="flex items-center gap-2">
                    <span className="text-slate-400 tabular-nums shrink-0">{entry.timestamp}</span>
                    <span
                      className={`uppercase text-[10px] font-semibold shrink-0 ${
                        entry.level === 'error'
                          ? 'text-rose-600 dark:text-rose-400'
                          : entry.level === 'warn'
                            ? 'text-amber-600 dark:text-amber-400'
                            : entry.level === 'success'
                              ? 'text-emerald-600 dark:text-emerald-400'
                              : 'text-sky-600 dark:text-sky-400'
                      }`}
                    >
                      {entry.level}
                    </span>
                    <span className="text-slate-800 dark:text-slate-200 truncate">{entry.message}</span>
                  </div>
                  {(entry.formula || entry.computedValue) && (
                    <div className="text-[11px] text-slate-500 dark:text-slate-400 truncate pl-16">
                      {entry.formula ? `${entry.formula}` : ''}
                      {entry.computedValue ? ` → ${entry.computedValue}` : ''}
                    </div>
                  )}
                </div>
                {entry.durationMs !== undefined && (
                  <span className="text-[11px] text-slate-400 tabular-nums shrink-0">
                    {entry.durationMs}ms
                  </span>
                )}
              </div>
            );
          })
        )}
      </div>
    </div>
  );
};
