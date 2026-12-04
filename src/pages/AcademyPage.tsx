import React, { useState } from 'react';
import { FunctionSquare, GraduationCap, Play } from 'lucide-react';
import { useApp } from '../contexts/AppContext';

interface Lesson {
  id: string;
  track: string;
  level: string;
  title: string;
  summary: string;
  modernFormula: string;
  legacyFormula: string;
  keyTakeaways: string[];
}

const ACADEMY_LESSONS: Lesson[] = [
  {
    id: 'let-lambda',
    track: 'Modern Excel 365',
    level: 'Intermediate',
    title: '01. Variable Binding with LET & Reusable Logic with LAMBDA',
    summary:
      'Eliminate duplicate sub-expressions in complex financial models by assigning named intermediate variables inside LET.',
    modernFormula: '=LET(rev, SUM(B2:E2), cogs, SUM(B5:E5), (rev - cogs) / rev)',
    legacyFormula: '=(SUM(B2:E2) - SUM(B5:E5)) / SUM(B2:E2)',
    keyTakeaways: [
      'LET evaluates each named expression once, improving recalculation speed on large workbooks.',
      'Pair LET with IFERROR to enforce clean zero-denominator handling.',
      'LAMBDA lets you encapsulate recurring tax, commission, or CAGR formulas without VBA.',
    ],
  },
  {
    id: 'xlookup-xmatch',
    track: 'Lookup Architecture',
    level: 'Foundational',
    title: '02. Replacing VLOOKUP with XLOOKUP & XMATCH',
    summary:
      'Perform resilient left-or-right lookups with built-in not-found fallbacks that never break when columns are inserted.',
    modernFormula: '=XLOOKUP("SKU-204", A2:A50, D2:D50, "Not Found")',
    legacyFormula: '=IFERROR(INDEX(D2:D50, MATCH("SKU-204", A2:A50, 0)), "Not Found")',
    keyTakeaways: [
      'XLOOKUP defaults to exact match, preventing silent approximate-match bugs.',
      'Legacy Excel users should pair INDEX + MATCH rather than column-indexed VLOOKUP.',
      'Use XMATCH for dynamic array positioning inside CHOOSECOLS or TAKE.',
    ],
  },
  {
    id: 'filter-unique-groupby',
    track: 'Dynamic Arrays',
    level: 'Advanced',
    title: '03. Dynamic Reporting with FILTER, SORT, UNIQUE & GROUPBY',
    summary:
      'Build live spilling summary tables directly from raw transaction ledgers without manual PivotTable refreshes.',
    modernFormula: '=SORT(UNIQUE(FILTER(B2:B100, D2:D100>10000)))',
    legacyFormula: '=COUNTIFS(D2:D100, ">10000")',
    keyTakeaways: [
      'Dynamic array formulas automatically expand and shrink when source rows change.',
      'GROUPBY and PIVOTBY bring formula-level aggregations with totals directly into Excel 365.',
      'Always leave clear empty rows below spilling formulas to prevent #SPILL! errors.',
    ],
  },
  {
    id: 'text-splitting',
    track: 'Data Normalization',
    level: 'Intermediate',
    title: '04. Delimiter Parsing with TEXTSPLIT, TEXTBEFORE & TEXTAFTER',
    summary:
      'Parse SKU codes, email domains, and CSV strings cleanly without brittle nested MID/FIND/LEN arithmetic.',
    modernFormula: '=TEXTBEFORE(TEXTAFTER(A2, "@"), ".")',
    legacyFormula: '=MID(A2, FIND("@", A2)+1, FIND(".", A2, FIND("@", A2))-FIND("@", A2)-1)',
    keyTakeaways: [
      'TEXTBEFORE and TEXTAFTER support instance_num parameters for multi-delimiter strings.',
      'TEXTSPLIT can split a single cell into multiple columns and rows simultaneously.',
    ],
  },
];

export const AcademyPage: React.FC = () => {
  const { setFormulaLabPrefill, setActivePage } = useApp();
  const [selectedId, setSelectedId] = useState(ACADEMY_LESSONS[0].id);
  const activeLesson = ACADEMY_LESSONS.find((l) => l.id === selectedId) || ACADEMY_LESSONS[0];

  return (
    <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-4 space-y-2 h-fit">
        <div className="px-2 py-1 flex items-center gap-2">
          <GraduationCap className="w-4 h-4 text-emerald-600" />
          <h2 className="font-display font-semibold text-base text-slate-900 dark:text-slate-100">
            Excel Engineering Curriculum
          </h2>
        </div>

        <div className="space-y-1.5">
          {ACADEMY_LESSONS.map((lesson) => {
            const active = lesson.id === activeLesson.id;
            return (
              <button
                key={lesson.id}
                type="button"
                onClick={() => setSelectedId(lesson.id)}
                className={`w-full text-left p-3 rounded-lg border transition-colors space-y-1 ${
                  active
                    ? 'border-emerald-500 bg-emerald-50/50 dark:bg-emerald-950/30'
                    : 'border-slate-200 dark:border-slate-800 hover:bg-slate-50 dark:hover:bg-slate-800/50'
                }`}
              >
                <div className="text-[11px] text-slate-500 dark:text-slate-400">
                  {lesson.track} · {lesson.level}
                </div>
                <div className="text-xs font-semibold text-slate-900 dark:text-slate-100">
                  {lesson.title}
                </div>
              </button>
            );
          })}
        </div>
      </div>

      <div className="lg:col-span-2 bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-6 space-y-5">
        <div className="space-y-1.5 border-b border-slate-200 dark:border-slate-800 pb-4">
          <div className="text-xs text-slate-500">
            {activeLesson.track} · {activeLesson.level}
          </div>
          <h3 className="font-display text-xl font-bold text-slate-900 dark:text-slate-100">
            {activeLesson.title}
          </h3>
          <p className="text-sm text-slate-600 dark:text-slate-400">{activeLesson.summary}</p>
        </div>

        <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
          <div className="p-4 rounded-xl bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800 space-y-1.5">
            <div className="text-xs font-semibold text-emerald-700 dark:text-emerald-300">
              Modern Excel 365 Pattern
            </div>
            <pre className="font-mono text-xs text-slate-800 dark:text-slate-200 whitespace-pre-wrap break-all">
              {activeLesson.modernFormula}
            </pre>
          </div>
          <div className="p-4 rounded-xl bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800 space-y-1.5">
            <div className="text-xs font-semibold text-sky-700 dark:text-sky-300">
              Legacy Compatible Pattern
            </div>
            <pre className="font-mono text-xs text-slate-800 dark:text-slate-200 whitespace-pre-wrap break-all">
              {activeLesson.legacyFormula}
            </pre>
          </div>
        </div>

        <div className="space-y-2">
          <h4 className="text-sm font-semibold text-slate-900 dark:text-slate-100">Engineering Takeaways</h4>
          <ul className="list-disc pl-5 text-sm text-slate-600 dark:text-slate-400 space-y-1.5">
            {activeLesson.keyTakeaways.map((t, i) => (
              <li key={i}>{t}</li>
            ))}
          </ul>
        </div>

        <div className="pt-2 flex flex-wrap gap-2">
          <button
            type="button"
            onClick={() => {
              setFormulaLabPrefill(activeLesson.modernFormula);
              setActivePage('formula-lab');
            }}
            className="inline-flex items-center gap-1.5 px-4 py-2 rounded-lg bg-emerald-600 text-white text-xs font-medium hover:bg-emerald-700"
          >
            <FunctionSquare className="w-3.5 h-3.5" />
            Practice in Formula Lab
          </button>
          <button
            type="button"
            onClick={() => setActivePage('engine-10k')}
            className="inline-flex items-center gap-1.5 px-4 py-2 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800"
          >
            <Play className="w-3.5 h-3.5" />
            Run Related 10K Exercises
          </button>
        </div>
      </div>
    </div>
  );
};
