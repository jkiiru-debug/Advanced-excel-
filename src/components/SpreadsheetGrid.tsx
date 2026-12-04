import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  ArrowDownAZ,
  ArrowUpZA,
  Bold,
  Clipboard,
  Copy,
  Download,
  Filter,
  Italic,
  Lock,
  MessageSquare,
  Plus,
  Redo2,
  Replace,
  Snowflake,
  Trash2,
  Undo2,
  Upload,
} from 'lucide-react';
import type { CellFormatType, CellStyle, CellValue, SheetData, WorkbookModel } from '../types/excel';
import { cellCoordsToRef, colIndexToLetter, evaluateWorkbook, refToCellCoords } from '../utils/formulaEngine';
import {
  createEmptySheet,
  exportSheetToSafeCsv,
  exportWorkbookToXlsx,
  formatCellDisplay,
  parseWorkbookFile,
} from '../utils/workbook';
import { useApp } from '../contexts/AppContext';

const DEFAULT_ROW_HEIGHT = 32;
const DEFAULT_COL_WIDTH = 124;
const OVERSCAN_ROWS = 8;

export interface GridExecutionHighlights {
  sheetName: string;
  activeCellRef?: string | null;
  completedRefs?: Set<string>;
  pendingRefs?: Set<string>;
  failedRefs?: Set<string>;
}

interface SpreadsheetGridProps {
  workbook: WorkbookModel;
  onChangeWorkbook: (next: WorkbookModel, recordUndo?: boolean) => void;
  onOpenInFormulaLab?: (formulaOrContext: string) => void;
  executionHighlights?: GridExecutionHighlights;
  focusCellRequest?: { sheetName: string; cellRef: string; nonce: number } | null;
  aiActiveCell?: string | null;
  aiPrecedentCells?: string[];
  aiAnswerCell?: string | null;
  aiTypingText?: string | null;
  aiPhaseLabel?: string;
}

export const SpreadsheetGrid: React.FC<SpreadsheetGridProps> = ({
  workbook,
  onChangeWorkbook,
  onOpenInFormulaLab,
  executionHighlights,
  focusCellRequest,
  aiActiveCell,
  aiPrecedentCells,
  aiAnswerCell,
  aiTypingText,
  aiPhaseLabel = 'AI typing...',
}) => {
  const { undoWorkbook, redoWorkbook, canUndo, canRedo, addNotification } = useApp();

  const activeSheet = useMemo(
    () => workbook.sheets.find((s) => s.name === workbook.activeSheet) || workbook.sheets[0] || createEmptySheet('Sheet1'),
    [workbook],
  );

  const evalResult = useMemo(() => evaluateWorkbook(workbook.sheets), [workbook.sheets]);
  const sheetEval = evalResult.sheets[activeSheet.name];

  const [selected, setSelected] = useState<{ row: number; col: number }>({ row: 0, col: 0 });
  const [editingCell, setEditingCell] = useState<{ row: number; col: number } | null>(null);
  const [draftValue, setDraftValue] = useState('');
  const [clipboardVal, setClipboardVal] = useState<{ value: CellValue; style?: CellStyle } | null>(null);

  const [showFindReplace, setShowFindReplace] = useState(false);
  const [findText, setFindText] = useState('');
  const [replaceText, setReplaceText] = useState('');
  const [rowFilterText, setRowFilterText] = useState('');
  const [showNoteEditor, setShowNoteEditor] = useState(false);
  const [noteDraft, setNoteDraft] = useState('');
  const [renamingSheet, setRenamingSheet] = useState<string | null>(null);
  const [sheetNameDraft, setSheetNameDraft] = useState('');

  // Virtualization scroll state
  const scrollRef = useRef<HTMLDivElement | null>(null);
  const [scrollTop, setScrollTop] = useState(0);
  const [viewportHeight, setViewportHeight] = useState(460);

  const fileInputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    setEditingCell(null);
    setRenamingSheet(null);
    setShowNoteEditor(false);
    setSelected((prev) => ({
      row: Math.min(prev.row, Math.max(0, activeSheet.rows.length - 1)),
      col: Math.min(prev.col, Math.max(0, (activeSheet.rows[0]?.length || 1) - 1)),
    }));
  }, [workbook.id, activeSheet.name, activeSheet.rows.length]);

  useEffect(() => {
    const el = scrollRef.current;
    if (!el) return;
    const updateSize = () => setViewportHeight(el.clientHeight || 460);
    updateSize();
    window.addEventListener('resize', updateSize);
    return () => window.removeEventListener('resize', updateSize);
  }, []);

  useEffect(() => {
    if (!focusCellRequest) return;
    const coords = refToCellCoords(focusCellRequest.cellRef);
    if (!coords) return;
    setSelected({ row: coords.row, col: coords.col });
    const el = scrollRef.current;
    if (el) {
      const targetTop = Math.max(0, coords.row * DEFAULT_ROW_HEIGHT - el.clientHeight / 3);
      el.scrollTo({ top: targetTop, behavior: 'smooth' });
    }
  }, [focusCellRequest]);

  useEffect(() => {
    const targetRef = aiActiveCell || aiAnswerCell;
    if (!targetRef) return;
    const coords = refToCellCoords(targetRef);
    if (!coords) return;
    setSelected({ row: coords.row, col: coords.col });
    const el = scrollRef.current;
    if (!el) return;

    const rowTop = coords.row * DEFAULT_ROW_HEIGHT;
    const rowBottom = rowTop + DEFAULT_ROW_HEIGHT;
    let colLeft = 48; // row number gutter
    for (let c = 0; c < coords.col; c++) {
      colLeft += activeSheet.colWidths[c] || DEFAULT_COL_WIDTH;
    }
    const colRight = colLeft + (activeSheet.colWidths[coords.col] || DEFAULT_COL_WIDTH);

    const viewTop = el.scrollTop + 32; // sticky header height
    const viewBottom = el.scrollTop + el.clientHeight;
    const viewLeft = el.scrollLeft;
    const viewRight = el.scrollLeft + el.clientWidth;

    const needsVertScroll = rowTop < viewTop || rowBottom > viewBottom;
    const needsHorizScroll = colLeft < viewLeft || colRight > viewRight;

    if (needsVertScroll || needsHorizScroll) {
      el.scrollTo({
        top: needsVertScroll ? Math.max(0, rowTop - el.clientHeight / 3) : el.scrollTop,
        left: needsHorizScroll ? Math.max(0, colLeft - 120) : el.scrollLeft,
        behavior: 'smooth',
      });
    }
  }, [aiActiveCell, aiAnswerCell, activeSheet.colWidths]);

  const precedentSet = useMemo(() => {
    return new Set((aiPrecedentCells || []).map((c) => c.trim().toUpperCase()));
  }, [aiPrecedentCells]);

  const normalizedAiActive = aiActiveCell ? aiActiveCell.trim().toUpperCase() : null;
  const normalizedAiAnswer = aiAnswerCell ? aiAnswerCell.trim().toUpperCase() : null;

  const selectedRef = cellCoordsToRef(selected.row, selected.col);
  const rawSelectedValue = activeSheet.rows[selected.row]?.[selected.col] ?? null;
  const computedSelectedValue = sheetEval?.computedRows?.[selected.row]?.[selected.col] ?? rawSelectedValue;
  const selectedStyle = activeSheet.cellStyles[selectedRef] || {};
  const selectedError = sheetEval?.errorsByCell?.[selectedRef];

  const updateActiveSheet = useCallback(
    (updater: (sheet: SheetData) => SheetData, recordUndo = true) => {
      const nextSheets = workbook.sheets.map((s) => (s.name === activeSheet.name ? updater(s) : s));
      onChangeWorkbook(
        {
          ...workbook,
          sheets: nextSheets,
          updatedAt: new Date().toISOString(),
        },
        recordUndo,
      );
    },
    [workbook, activeSheet.name, onChangeWorkbook],
  );

  const parseInputValue = (raw: string): CellValue => {
    if (raw === '') return null;
    if (raw.startsWith('=')) return raw;
    if (raw.toUpperCase() === 'TRUE') return true;
    if (raw.toUpperCase() === 'FALSE') return false;
    if (/^-?\d+(\.\d+)?$/.test(raw.trim())) {
      const n = Number(raw.trim());
      if (!Number.isNaN(n)) return n;
    }
    return raw;
  };

  const commitCellEdit = (row: number, col: number, raw: string) => {
    const parsed = parseInputValue(raw);
    updateActiveSheet((sheet) => {
      const nextRows = sheet.rows.map((r) => [...r]);
      while (nextRows.length <= row) {
        nextRows.push(Array(nextRows[0]?.length || 10).fill(null));
      }
      while (nextRows[row].length <= col) {
        nextRows[row].push(null);
      }
      nextRows[row][col] = parsed;
      return { ...sheet, rows: nextRows };
    });
    setEditingCell(null);
  };

  const startEditing = (row: number, col: number, initialChar?: string) => {
    if (activeSheet.protected) {
      addNotification({ title: 'Sheet Protected', message: 'Unlock sheet protection before editing.', type: 'warning' });
      return;
    }
    const current = activeSheet.rows[row]?.[col];
    setEditingCell({ row, col });
    setDraftValue(initialChar !== undefined ? initialChar : current !== null && current !== undefined ? String(current) : '');
  };

  const updateSelectedStyle = (patch: Partial<CellStyle>) => {
    updateActiveSheet((sheet) => {
      const existing = sheet.cellStyles[selectedRef] || {};
      return {
        ...sheet,
        cellStyles: {
          ...sheet.cellStyles,
          [selectedRef]: { ...existing, ...patch },
        },
      };
    });
  };

  const handleInsertRow = () => {
    updateActiveSheet((sheet) => {
      const colCount = sheet.rows[0]?.length || 10;
      const nextRows = [...sheet.rows];
      nextRows.splice(selected.row + 1, 0, Array(colCount).fill(null));
      return { ...sheet, rows: nextRows };
    });
  };

  const handleDeleteRow = () => {
    if (activeSheet.rows.length <= 2) return;
    const nextLength = activeSheet.rows.length - 1;
    updateActiveSheet((sheet) => {
      const nextRows = sheet.rows.filter((_, idx) => idx !== selected.row);
      return { ...sheet, rows: nextRows };
    });
    setSelected((prev) => ({ ...prev, row: Math.min(prev.row, nextLength - 1) }));
  };

  const handleInsertColumn = () => {
    updateActiveSheet((sheet) => ({
      ...sheet,
      rows: sheet.rows.map((r) => {
        const copy = [...r];
        copy.splice(selected.col + 1, 0, null);
        return copy;
      }),
    }));
  };

  const handleDeleteColumn = () => {
    const curCols = activeSheet.rows[0]?.length || 0;
    if (curCols <= 2) return;
    updateActiveSheet((sheet) => ({
      ...sheet,
      rows: sheet.rows.map((r) => r.filter((_, idx) => idx !== selected.col)),
    }));
    setSelected((prev) => ({ ...prev, col: Math.min(prev.col, curCols - 2) }));
  };

  const handleSortColumn = (direction: 'asc' | 'desc') => {
    updateActiveSheet((sheet) => {
      if (sheet.rows.length <= 1) return sheet;
      const header = sheet.rows[0];
      const dataRows = sheet.rows.slice(1);
      const nonEmpty: CellValue[][] = [];
      const empty: CellValue[][] = [];
      for (const r of dataRows) {
        if (r.some((c) => c !== null && c !== undefined && c !== '')) nonEmpty.push(r);
        else empty.push(r);
      }
      nonEmpty.sort((a, b) => {
        const va = a[selected.col];
        const vb = b[selected.col];
        if (typeof va === 'number' && typeof vb === 'number') {
          return direction === 'asc' ? va - vb : vb - va;
        }
        const sa = String(va ?? '');
        const sb = String(vb ?? '');
        return direction === 'asc' ? sa.localeCompare(sb) : sb.localeCompare(sa);
      });
      return { ...sheet, rows: [header, ...nonEmpty, ...empty] };
    });
  };

  const handleFindReplaceAll = () => {
    if (!findText) return;
    let count = 0;
    updateActiveSheet((sheet) => ({
      ...sheet,
      rows: sheet.rows.map((r) =>
        r.map((cell) => {
          if (typeof cell === 'string' && cell.includes(findText)) {
            count += 1;
            return cell.split(findText).join(replaceText);
          }
          return cell;
        }),
      ),
    }));
    addNotification({
      title: 'Find & Replace',
      message: `Updated ${count} cell(s).`,
      type: 'info',
    });
  };

  const handleAddSheet = () => {
    let idx = workbook.sheets.length + 1;
    let candidate = `Sheet${idx}`;
    const existingNames = new Set(workbook.sheets.map((s) => s.name));
    while (existingNames.has(candidate)) {
      idx += 1;
      candidate = `Sheet${idx}`;
    }
    const newSheet = createEmptySheet(candidate, 30, 12);
    onChangeWorkbook({
      ...workbook,
      activeSheet: newSheet.name,
      sheets: [...workbook.sheets, newSheet],
      updatedAt: new Date().toISOString(),
    });
  };

  const handleDeleteSheet = (sheetName: string) => {
    if (workbook.sheets.length <= 1) return;
    const remaining = workbook.sheets.filter((s) => s.name !== sheetName);
    onChangeWorkbook({
      ...workbook,
      activeSheet: workbook.activeSheet === sheetName ? remaining[0].name : workbook.activeSheet,
      sheets: remaining,
      updatedAt: new Date().toISOString(),
    });
  };

  const handleCommitSheetRename = (oldName: string) => {
    const trimmed = sheetNameDraft.trim().slice(0, 31);
    setRenamingSheet(null);
    if (!trimmed || trimmed === oldName || workbook.sheets.some((s) => s.name === trimmed)) return;
    onChangeWorkbook({
      ...workbook,
      activeSheet: workbook.activeSheet === oldName ? trimmed : workbook.activeSheet,
      sheets: workbook.sheets.map((s) => (s.name === oldName ? { ...s, name: trimmed } : s)),
      updatedAt: new Date().toISOString(),
    });
  };

  const handleCopy = () => {
    setClipboardVal({ value: rawSelectedValue, style: selectedStyle });
  };

  const handlePaste = () => {
    if (!clipboardVal) return;
    updateActiveSheet((sheet) => {
      const nextRows = sheet.rows.map((r) => [...r]);
      while (nextRows.length <= selected.row) {
        nextRows.push(Array(nextRows[0]?.length || 10).fill(null));
      }
      while (nextRows[selected.row].length <= selected.col) {
        nextRows[selected.row].push(null);
      }
      nextRows[selected.row][selected.col] = clipboardVal.value;
      const nextStyles = { ...sheet.cellStyles };
      if (clipboardVal.style) {
        nextStyles[selectedRef] = { ...clipboardVal.style };
      }
      return { ...sheet, rows: nextRows, cellStyles: nextStyles };
    });
  };

  const handleFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      if (file.size > 15 * 1024 * 1024) {
        addNotification({ title: 'File Too Large', message: 'Maximum file size is 15 MB.', type: 'error' });
        return;
      }
      const buffer = await file.arrayBuffer();
      const parsed = parseWorkbookFile(file.name, buffer);
      onChangeWorkbook({ ...parsed, workspaceId: workbook.workspaceId, ownerId: workbook.ownerId }, true);
      addNotification({ title: 'Workbook Imported', message: `Loaded "${parsed.name}" (${parsed.sheets.length} sheet(s)).`, type: 'success' });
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

  // Filtered row indices for display without mutating underlying sheet
  const visibleRowIndices = useMemo(() => {
    const q = rowFilterText.trim().toLowerCase();
    if (!q) return activeSheet.rows.map((_, idx) => idx);
    return activeSheet.rows
      .map((row, idx) => ({ row, idx }))
      .filter(({ row, idx }) => idx === 0 || row.some((c) => String(c ?? '').toLowerCase().includes(q)))
      .map(({ idx }) => idx);
  }, [activeSheet.rows, rowFilterText]);

  const colCount = Math.max(...activeSheet.rows.map((r) => r.length), 10);
  const totalHeight = visibleRowIndices.length * DEFAULT_ROW_HEIGHT;
  const startVisIdx = Math.max(0, Math.floor(scrollTop / DEFAULT_ROW_HEIGHT) - OVERSCAN_ROWS);
  const visibleCount = Math.ceil(viewportHeight / DEFAULT_ROW_HEIGHT) + OVERSCAN_ROWS * 2;
  const endVisIdx = Math.min(visibleRowIndices.length, startVisIdx + visibleCount);
  const renderedIndices = visibleRowIndices.slice(startVisIdx, endVisIdx);

  const handleGridKeyDown = (e: React.KeyboardEvent) => {
    if (editingCell) return;
    if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'c') {
      e.preventDefault();
      handleCopy();
      return;
    }
    if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'v') {
      e.preventDefault();
      handlePaste();
      return;
    }
    if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'z') {
      e.preventDefault();
      undoWorkbook();
      return;
    }
    if (e.key === 'ArrowDown') {
      e.preventDefault();
      setSelected((s) => ({ ...s, row: Math.min(activeSheet.rows.length - 1, s.row + 1) }));
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      setSelected((s) => ({ ...s, row: Math.max(0, s.row - 1) }));
    } else if (e.key === 'ArrowRight' || e.key === 'Tab') {
      e.preventDefault();
      setSelected((s) => ({ ...s, col: Math.min(colCount - 1, s.col + 1) }));
    } else if (e.key === 'ArrowLeft') {
      e.preventDefault();
      setSelected((s) => ({ ...s, col: Math.max(0, s.col - 1) }));
    } else if (e.key === 'Enter' || e.key === 'F2') {
      e.preventDefault();
      startEditing(selected.row, selected.col);
    } else if (e.key === 'Backspace' || e.key === 'Delete') {
      e.preventDefault();
      commitCellEdit(selected.row, selected.col, '');
    } else if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) {
      startEditing(selected.row, selected.col, e.key);
    }
  };

  return (
    <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl flex flex-col overflow-hidden">
      {/* Primary Formatting & Workbook Toolbar */}
      <div className="px-3 py-2 border-b border-slate-200 dark:border-slate-800 flex flex-wrap items-center gap-1.5 bg-slate-50 dark:bg-slate-950/60">
        <button
          type="button"
          onClick={undoWorkbook}
          disabled={!canUndo}
          title="Undo (Ctrl+Z)"
          className="p-1.5 rounded hover:bg-slate-200 dark:hover:bg-slate-800 disabled:opacity-35 text-slate-700 dark:text-slate-300"
        >
          <Undo2 className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={redoWorkbook}
          disabled={!canRedo}
          title="Redo"
          className="p-1.5 rounded hover:bg-slate-200 dark:hover:bg-slate-800 disabled:opacity-35 text-slate-700 dark:text-slate-300"
        >
          <Redo2 className="w-4 h-4" />
        </button>

        <span className="h-4 w-px bg-slate-200 dark:bg-slate-800 mx-1" />

        <button
          type="button"
          onClick={handleCopy}
          title="Copy cell (Ctrl+C)"
          className="p-1.5 rounded hover:bg-slate-200 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-300"
        >
          <Copy className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={handlePaste}
          disabled={!clipboardVal}
          title="Paste cell (Ctrl+V)"
          className="p-1.5 rounded hover:bg-slate-200 dark:hover:bg-slate-800 disabled:opacity-35 text-slate-700 dark:text-slate-300"
        >
          <Clipboard className="w-4 h-4" />
        </button>

        <span className="h-4 w-px bg-slate-200 dark:bg-slate-800 mx-1" />

        <button
          type="button"
          onClick={() => updateSelectedStyle({ bold: !selectedStyle.bold })}
          title="Bold"
          className={`p-1.5 rounded ${
            selectedStyle.bold ? 'bg-emerald-100 dark:bg-emerald-900/50 text-emerald-700 dark:text-emerald-300' : 'hover:bg-slate-200 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-300'
          }`}
        >
          <Bold className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => updateSelectedStyle({ italic: !selectedStyle.italic })}
          title="Italic"
          className={`p-1.5 rounded ${
            selectedStyle.italic ? 'bg-emerald-100 dark:bg-emerald-900/50 text-emerald-700 dark:text-emerald-300' : 'hover:bg-slate-200 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-300'
          }`}
        >
          <Italic className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => updateSelectedStyle({ align: 'left' })}
          title="Align Left"
          className="p-1.5 rounded hover:bg-slate-200 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-300"
        >
          <AlignLeft className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => updateSelectedStyle({ align: 'center' })}
          title="Align Center"
          className="p-1.5 rounded hover:bg-slate-200 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-300"
        >
          <AlignCenter className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => updateSelectedStyle({ align: 'right' })}
          title="Align Right"
          className="p-1.5 rounded hover:bg-slate-200 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-300"
        >
          <AlignRight className="w-4 h-4" />
        </button>

        <select
          aria-label="Number format"
          value={selectedStyle.format || 'general'}
          onChange={(e) => updateSelectedStyle({ format: e.target.value as CellFormatType })}
          className="text-xs px-2 py-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-700 dark:text-slate-200"
        >
          <option value="general">General</option>
          <option value="number">Number</option>
          <option value="currency">Currency ($)</option>
          <option value="percent">Percent (%)</option>
          <option value="date">Date</option>
          <option value="text">Text</option>
        </select>

        <input
          type="color"
          aria-label="Cell fill color"
          value={selectedStyle.bgColor || '#ffffff'}
          onChange={(e) => updateSelectedStyle({ bgColor: e.target.value })}
          className="w-6 h-6 rounded border border-slate-300 dark:border-slate-700 cursor-pointer p-0"
          title="Cell Background Color"
        />

        <span className="h-4 w-px bg-slate-200 dark:bg-slate-800 mx-1" />

        <button
          type="button"
          onClick={handleInsertRow}
          className="px-2 py-1 text-xs rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-200 whitespace-nowrap"
        >
          + Row
        </button>
        <button
          type="button"
          onClick={handleDeleteRow}
          className="px-2 py-1 text-xs rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-200 whitespace-nowrap"
        >
          - Row
        </button>
        <button
          type="button"
          onClick={handleInsertColumn}
          className="px-2 py-1 text-xs rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-200 whitespace-nowrap"
        >
          + Col
        </button>
        <button
          type="button"
          onClick={handleDeleteColumn}
          className="px-2 py-1 text-xs rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-200 whitespace-nowrap"
        >
          - Col
        </button>

        <span className="h-4 w-px bg-slate-200 dark:bg-slate-800 mx-1" />

        <button
          type="button"
          onClick={() => handleSortColumn('asc')}
          title="Sort Column A-Z"
          className="p-1.5 rounded hover:bg-slate-200 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-300"
        >
          <ArrowDownAZ className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => handleSortColumn('desc')}
          title="Sort Column Z-A"
          className="p-1.5 rounded hover:bg-slate-200 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-300"
        >
          <ArrowUpZA className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => updateActiveSheet((s) => ({ ...s, frozenRows: s.frozenRows > 0 ? 0 : 1 }))}
          title="Freeze / Unfreeze Top Row"
          className={`p-1.5 rounded ${
            activeSheet.frozenRows > 0 ? 'bg-sky-100 dark:bg-sky-900/40 text-sky-700 dark:text-sky-300' : 'hover:bg-slate-200 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-300'
          }`}
        >
          <Snowflake className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => updateActiveSheet((s) => ({ ...s, protected: !s.protected }))}
          title={activeSheet.protected ? 'Unlock Sheet' : 'Protect Sheet'}
          className={`p-1.5 rounded ${
            activeSheet.protected ? 'bg-amber-100 dark:bg-amber-900/40 text-amber-700 dark:text-amber-300' : 'hover:bg-slate-200 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-300'
          }`}
        >
          <Lock className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => {
            setNoteDraft(selectedStyle.note || '');
            setShowNoteEditor((v) => !v);
          }}
          title="Cell Note / Comment"
          className={`p-1.5 rounded ${
            selectedStyle.note ? 'bg-amber-100 dark:bg-amber-900/40 text-amber-700 dark:text-amber-300' : 'hover:bg-slate-200 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-300'
          }`}
        >
          <MessageSquare className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => setShowFindReplace((v) => !v)}
          title="Find & Replace"
          className="p-1.5 rounded hover:bg-slate-200 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-300"
        >
          <Replace className="w-4 h-4" />
        </button>

        <div className="ml-auto flex items-center gap-1.5">
          <div className="relative hidden sm:block">
            <Filter className="w-3.5 h-3.5 text-slate-400 absolute left-2 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={rowFilterText}
              onChange={(e) => setRowFilterText(e.target.value)}
              placeholder="Filter rows..."
              className="pl-7 pr-2 py-1 text-xs rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-700 dark:text-slate-200 w-32"
            />
          </div>

          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx,.xls,.csv"
            onChange={handleFileUpload}
            className="hidden"
          />
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            className="inline-flex items-center gap-1 px-2.5 py-1 rounded text-xs font-medium border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-200 whitespace-nowrap"
          >
            <Upload className="w-3.5 h-3.5" />
            Import
          </button>
          <button
            type="button"
            onClick={() => exportWorkbookToXlsx(workbook)}
            className="inline-flex items-center gap-1 px-2.5 py-1 rounded text-xs font-medium bg-slate-900 dark:bg-slate-100 text-white dark:text-slate-900 hover:opacity-90 whitespace-nowrap"
          >
            <Download className="w-3.5 h-3.5" />
            Export .xlsx
          </button>
          <button
            type="button"
            onClick={() => exportSheetToSafeCsv(activeSheet)}
            className="inline-flex items-center gap-1 px-2.5 py-1 rounded text-xs font-medium border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-200 whitespace-nowrap"
          >
            CSV
          </button>
        </div>
      </div>

      {/* Find & Replace Drawer */}
      {showFindReplace && (
        <div className="px-3 py-2 border-b border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950 flex flex-wrap items-center gap-2 text-xs">
          <input
            type="text"
            value={findText}
            onChange={(e) => setFindText(e.target.value)}
            placeholder="Find..."
            className="px-2.5 py-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-800 dark:text-slate-100"
          />
          <input
            type="text"
            value={replaceText}
            onChange={(e) => setReplaceText(e.target.value)}
            placeholder="Replace with..."
            className="px-2.5 py-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-800 dark:text-slate-100"
          />
          <button
            type="button"
            onClick={handleFindReplaceAll}
            className="px-3 py-1 rounded bg-emerald-600 text-white font-medium hover:bg-emerald-700"
          >
            Replace All
          </button>
        </div>
      )}

      {/* Cell Note Drawer */}
      {showNoteEditor && (
        <div className="px-3 py-2 border-b border-slate-200 dark:border-slate-800 bg-amber-50/50 dark:bg-amber-950/20 flex items-center gap-2 text-xs">
          <span className="font-mono font-semibold text-amber-800 dark:text-amber-300">Note ({selectedRef}):</span>
          <input
            type="text"
            value={noteDraft}
            onChange={(e) => setNoteDraft(e.target.value)}
            placeholder="Attach review comment or audit note..."
            className="flex-1 px-2.5 py-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-800 dark:text-slate-100"
          />
          <button
            type="button"
            onClick={() => {
              updateSelectedStyle({ note: noteDraft.trim() || undefined });
              setShowNoteEditor(false);
            }}
            className="px-3 py-1 rounded bg-slate-900 dark:bg-slate-100 text-white dark:text-slate-900 font-medium"
          >
            Save Note
          </button>
        </div>
      )}

      {/* Formula Bar */}
      <div className="px-3 py-1.5 border-b border-slate-200 dark:border-slate-800 flex items-center gap-2 bg-white dark:bg-slate-900">
        <span className="w-16 text-center font-mono text-xs font-semibold px-2 py-1 rounded bg-slate-100 dark:bg-slate-800 text-slate-800 dark:text-slate-200 tabular-nums">
          {selectedRef}
        </span>
        <span className="font-mono text-xs font-semibold text-emerald-600 dark:text-emerald-400">fx</span>
        <input
          type="text"
          value={
            editingCell?.row === selected.row && editingCell?.col === selected.col
              ? draftValue
              : normalizedAiActive === selectedRef && aiTypingText !== null && aiTypingText !== undefined
                ? aiTypingText
                : rawSelectedValue !== null && rawSelectedValue !== undefined
                  ? String(rawSelectedValue)
                  : ''
          }
          onFocus={() => {
            if (!editingCell) startEditing(selected.row, selected.col);
          }}
          onChange={(e) => setDraftValue(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === 'Enter') {
              commitCellEdit(selected.row, selected.col, draftValue);
            } else if (e.key === 'Escape') {
              setEditingCell(null);
            }
          }}
          placeholder="Enter value or Excel formula (e.g., =SUM(B2:B10))"
          className="flex-1 font-mono text-xs px-2.5 py-1 rounded border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100 focus:outline-none focus:ring-1 focus:ring-emerald-600"
        />
        {typeof rawSelectedValue === 'string' && rawSelectedValue.startsWith('=') && (
          <div className="flex items-center gap-2 text-xs">
            <span className="font-mono text-slate-500 dark:text-slate-400 tabular-nums">
              = {formatCellDisplay(computedSelectedValue, selectedStyle)}
            </span>
            {onOpenInFormulaLab && (
              <button
                type="button"
                onClick={() => onOpenInFormulaLab(rawSelectedValue)}
                className="text-xs font-medium text-emerald-600 dark:text-emerald-400 hover:underline whitespace-nowrap"
              >
                Inspect in Lab
              </button>
            )}
          </div>
        )}
        {selectedError && (
          <span className="text-xs text-rose-600 dark:text-rose-400 truncate max-w-[200px]" title={selectedError}>
            {selectedError}
          </span>
        )}
      </div>

      {/* Virtualized Spreadsheet Viewport */}
      <div
        ref={scrollRef}
        tabIndex={0}
        onScroll={(e) => setScrollTop(e.currentTarget.scrollTop)}
        onKeyDown={handleGridKeyDown}
        className="relative overflow-auto h-[460px] focus:outline-none select-none bg-white dark:bg-slate-950"
      >
        <div style={{ minWidth: colCount * DEFAULT_COL_WIDTH + 52 }}>
          {/* Sticky Column Headers */}
          <div className="sticky top-0 z-20 flex bg-slate-100 dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800">
            <div className="w-12 shrink-0 h-8 border-r border-slate-200 dark:border-slate-800 flex items-center justify-center text-[11px] font-mono text-slate-400">
              #
            </div>
            {Array.from({ length: colCount }, (_, c) => {
              const width = activeSheet.colWidths[c] || DEFAULT_COL_WIDTH;
              return (
                <div
                  key={c}
                  style={{ width }}
                  className={`shrink-0 h-8 border-r border-slate-200 dark:border-slate-800 flex items-center justify-center text-xs font-mono font-semibold relative ${
                    selected.col === c
                      ? 'bg-emerald-50 dark:bg-emerald-950/60 text-emerald-700 dark:text-emerald-300'
                      : 'text-slate-600 dark:text-slate-400'
                  }`}
                >
                  {colIndexToLetter(c)}
                  <button
                    type="button"
                    aria-label={`Widen column ${colIndexToLetter(c)}`}
                    onClick={() =>
                      updateActiveSheet(
                        (s) => ({
                          ...s,
                          colWidths: { ...s.colWidths, [c]: Math.min(340, (s.colWidths[c] || DEFAULT_COL_WIDTH) + 28) },
                        }),
                        false,
                      )
                    }
                    className="absolute right-0 top-0 bottom-0 w-1.5 cursor-col-resize hover:bg-emerald-500/40"
                    title="Click to widen column"
                  />
                </div>
              );
            })}
          </div>

          {/* Virtual Spacer */}
          <div style={{ height: totalHeight, position: 'relative' }}>
            <div style={{ transform: `translateY(${startVisIdx * DEFAULT_ROW_HEIGHT}px)` }}>
              {renderedIndices.map((rowIdx) => {
                const row = activeSheet.rows[rowIdx] || [];
                const isFrozenHeader = activeSheet.frozenRows > 0 && rowIdx === 0;
                return (
                  <div
                    key={rowIdx}
                    style={{ height: DEFAULT_ROW_HEIGHT }}
                    className={`flex border-b border-slate-100 dark:border-slate-800/80 ${
                      isFrozenHeader ? 'bg-slate-50/90 dark:bg-slate-900/70 font-semibold' : ''
                    }`}
                  >
                    <div
                      className={`w-12 shrink-0 border-r border-slate-200 dark:border-slate-800 flex items-center justify-center text-xs font-mono tabular-nums ${
                        selected.row === rowIdx
                          ? 'bg-emerald-50 dark:bg-emerald-950/60 text-emerald-700 dark:text-emerald-300 font-semibold'
                          : 'bg-slate-50 dark:bg-slate-900 text-slate-400'
                      }`}
                    >
                      {rowIdx + 1}
                    </div>
                    {Array.from({ length: colCount }, (_, colIdx) => {
                      const ref = cellCoordsToRef(rowIdx, colIdx);
                      const style = activeSheet.cellStyles[ref] || {};
                      const raw = row[colIdx] ?? null;
                      const computed = sheetEval?.computedRows?.[rowIdx]?.[colIdx] ?? raw;
                      const err = sheetEval?.errorsByCell?.[ref];
                      const isSel = selected.row === rowIdx && selected.col === colIdx;
                      const isEditing = editingCell?.row === rowIdx && editingCell?.col === colIdx;
                      const width = activeSheet.colWidths[colIdx] || DEFAULT_COL_WIDTH;
                      const isNumeric = typeof computed === 'number';
                      const align = style.align || (isNumeric ? 'right' : 'left');

                      const matchesHighlightSheet =
                        executionHighlights && executionHighlights.sheetName === activeSheet.name;
                      const isExecActive =
                        matchesHighlightSheet && executionHighlights?.activeCellRef === ref;
                      const isExecFailed =
                        matchesHighlightSheet && executionHighlights?.failedRefs?.has(ref);
                      const isExecCompleted =
                        matchesHighlightSheet && executionHighlights?.completedRefs?.has(ref);
                      const isExecPending =
                        matchesHighlightSheet && executionHighlights?.pendingRefs?.has(ref);

                      const isAiActive = normalizedAiActive === ref;
                      const isAiPrecedent = !isAiActive && precedentSet.has(ref);
                      const isAiAnswer = normalizedAiAnswer === ref;

                      const execCellClass = isAiActive
                        ? 'ring-2 ring-inset ring-emerald-500 bg-emerald-50/85 dark:bg-emerald-950/50 z-20'
                        : isAiAnswer
                          ? 'ring-2 ring-inset ring-emerald-600 bg-emerald-50/80 dark:bg-emerald-950/45 z-10'
                          : isAiPrecedent
                            ? 'outline-2 outline-dashed -outline-offset-2 outline-sky-500 bg-sky-50/45 dark:bg-sky-950/25 z-10'
                            : isExecActive
                              ? 'ring-2 ring-inset ring-amber-500 bg-amber-50/80 dark:bg-amber-950/40 z-10'
                              : isExecFailed
                                ? 'ring-1 ring-inset ring-rose-500 bg-rose-50/70 dark:bg-rose-950/35'
                                : isExecCompleted
                                  ? 'bg-emerald-50/45 dark:bg-emerald-950/20'
                                  : isExecPending
                                    ? 'outline-1 outline-dashed -outline-offset-2 outline-slate-300 dark:outline-slate-700'
                                    : '';

                      const showAiTypingOverlay =
                        isAiActive && aiTypingText !== null && aiTypingText !== undefined;

                      return (
                        <div
                          key={colIdx}
                          style={{
                            width,
                            backgroundColor: style.bgColor || undefined,
                            color: style.textColor || undefined,
                          }}
                          onClick={() => {
                            if (editingCell && (editingCell.row !== rowIdx || editingCell.col !== colIdx)) {
                              commitCellEdit(editingCell.row, editingCell.col, draftValue);
                            }
                            setSelected({ row: rowIdx, col: colIdx });
                          }}
                          onDoubleClick={() => startEditing(rowIdx, colIdx)}
                          className={`shrink-0 h-full border-r border-slate-100 dark:border-slate-800/80 px-2 flex items-center text-xs relative cursor-cell ${
                            isAiActive || isAiAnswer ? 'overflow-visible' : 'overflow-hidden'
                          } transition-colors ${
                            isSel && !isExecActive && !isAiActive && !isAiAnswer
                              ? 'ring-2 ring-inset ring-emerald-600 z-10'
                              : ''
                          } ${execCellClass} ${style.bold || isAiAnswer ? 'font-semibold' : ''} ${style.italic ? 'italic' : ''} ${
                            align === 'right' ? 'justify-end text-right' : align === 'center' ? 'justify-center text-center' : 'justify-start text-left'
                          } ${err ? 'text-rose-600 dark:text-rose-400 bg-rose-50/40 dark:bg-rose-950/20' : 'text-slate-800 dark:text-slate-200'}`}
                        >
                          {isAiActive && (
                            <span
                              className={`pointer-events-none absolute left-0 z-30 px-1.5 py-0.5 rounded bg-slate-900 dark:bg-emerald-600 text-white text-[10px] font-medium whitespace-nowrap shadow-xs ${
                                rowIdx === 0 ? 'top-full mt-0.5' : '-top-5'
                              }`}
                            >
                              {aiPhaseLabel}
                            </span>
                          )}
                          {isAiAnswer && !isAiActive && (
                            <span
                              className={`pointer-events-none absolute right-0 z-20 px-1.5 py-0.5 rounded bg-emerald-600 text-white text-[10px] font-medium whitespace-nowrap shadow-xs ${
                                rowIdx === 0 ? 'top-full mt-0.5' : '-top-5'
                              }`}
                            >
                              Answer
                            </span>
                          )}
                          {isEditing ? (
                            <input
                              autoFocus
                              type="text"
                              value={draftValue}
                              onChange={(e) => setDraftValue(e.target.value)}
                              onBlur={() => commitCellEdit(rowIdx, colIdx, draftValue)}
                              onKeyDown={(e) => {
                                if (e.key === 'Enter') {
                                  e.preventDefault();
                                  commitCellEdit(rowIdx, colIdx, draftValue);
                                  setSelected({ row: Math.min(activeSheet.rows.length - 1, rowIdx + 1), col: colIdx });
                                } else if (e.key === 'Escape') {
                                  e.preventDefault();
                                  setEditingCell(null);
                                }
                              }}
                              className="w-full h-full bg-white dark:bg-slate-900 font-mono text-xs px-1 focus:outline-none"
                            />
                          ) : showAiTypingOverlay ? (
                            <span className="truncate w-full font-mono text-emerald-700 dark:text-emerald-300">
                              {aiTypingText}
                              <span className="inline-block w-1.5 h-3.5 ml-0.5 align-middle bg-emerald-600 dark:bg-emerald-400 animate-pulse" />
                            </span>
                          ) : (
                            <span className={`truncate w-full ${isNumeric ? 'font-mono tabular-nums' : ''}`}>
                              {formatCellDisplay(computed, style)}
                            </span>
                          )}
                          {style.note && (
                            <span
                              title={style.note}
                              className="absolute top-0 right-0 w-2 h-2 bg-amber-500"
                              style={{ clipPath: 'polygon(0 0, 100% 0, 100% 100%)' }}
                            />
                          )}
                        </div>
                      );
                    })}
                  </div>
                );
              })}
            </div>
          </div>
        </div>
      </div>

      {/* Worksheet Tabs & Engine Summary Bar */}
      <div className="px-3 py-2 border-t border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950/70 flex flex-wrap items-center justify-between gap-2">
        <div className="flex items-center gap-1 overflow-x-auto">
          {workbook.sheets.map((s) => {
            const isActive = s.name === activeSheet.name;
            return (
              <div key={s.id} className="flex items-center">
                {renamingSheet === s.name ? (
                  <input
                    autoFocus
                    value={sheetNameDraft}
                    onChange={(e) => setSheetNameDraft(e.target.value)}
                    onBlur={() => handleCommitSheetRename(s.name)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') handleCommitSheetRename(s.name);
                      if (e.key === 'Escape') setRenamingSheet(null);
                    }}
                    className="px-2 py-1 text-xs rounded border border-emerald-600 bg-white dark:bg-slate-900 text-slate-900 dark:text-slate-100 w-28"
                  />
                ) : (
                  <button
                    type="button"
                    onClick={() => onChangeWorkbook({ ...workbook, activeSheet: s.name }, false)}
                    onDoubleClick={() => {
                      setRenamingSheet(s.name);
                      setSheetNameDraft(s.name);
                    }}
                    title="Double-click to rename worksheet"
                    className={`px-3 py-1 rounded-md text-xs font-medium transition-colors whitespace-nowrap flex items-center gap-1.5 ${
                      isActive
                        ? 'bg-white dark:bg-slate-900 text-emerald-700 dark:text-emerald-300 border border-slate-200 dark:border-slate-700 shadow-xs'
                        : 'text-slate-600 dark:text-slate-400 hover:bg-slate-200/70 dark:hover:bg-slate-800'
                    }`}
                  >
                    <span>{s.name}</span>
                    {workbook.sheets.length > 1 && isActive && (
                      <Trash2
                        className="w-3 h-3 text-slate-400 hover:text-rose-600"
                        onClick={(ev) => {
                          ev.stopPropagation();
                          handleDeleteSheet(s.name);
                        }}
                      />
                    )}
                  </button>
                )}
              </div>
            );
          })}
          <button
            type="button"
            onClick={handleAddSheet}
            className="p-1.5 rounded-md text-slate-500 hover:text-slate-900 dark:hover:text-slate-100 hover:bg-slate-200/70 dark:hover:bg-slate-800"
            title="Add Worksheet"
          >
            <Plus className="w-3.5 h-3.5" />
          </button>
        </div>

        <div className="flex items-center gap-3 text-xs text-slate-500 dark:text-slate-400 font-mono tabular-nums">
          <span>{activeSheet.rows.length.toLocaleString()} rows × {colCount} cols</span>
          <span aria-hidden="true">·</span>
          <span>{evalResult.verifiedCount} verified formulas</span>
          {evalResult.errorCount > 0 && (
            <>
              <span aria-hidden="true">·</span>
              <span className="text-rose-600 dark:text-rose-400">{evalResult.errorCount} error(s)</span>
            </>
          )}
        </div>
      </div>
    </div>
  );
};
