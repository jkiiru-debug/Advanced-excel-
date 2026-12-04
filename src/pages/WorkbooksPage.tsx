import React, { useRef, useState } from 'react';
import {
  Copy,
  Download,
  FilePlus2,
  Folder,
  History,
  Trash2,
  Upload,
} from 'lucide-react';
import { useApp } from '../contexts/AppContext';
import type { WorkbookModel, WorkbookVersionSnapshot } from '../types/excel';
import { listWorkbookVersionsCloud } from '../services/cloudStorage';
import { exportWorkbookToXlsx, parseWorkbookFile } from '../utils/workbook';

export const WorkbooksPage: React.FC = () => {
  const {
    workbooks,
    activeWorkbook,
    setActiveWorkbook,
    openWorkbookById,
    createNewWorkbook,
    duplicateWorkbook,
    deleteWorkbook,
    setActivePage,
    user,
    cloudStatus,
    addNotification,
  } = useApp();

  const [search, setSearch] = useState('');
  const [folderFilter, setFolderFilter] = useState('All');
  const [versionsModalWb, setVersionsModalWb] = useState<WorkbookModel | null>(null);
  const [versions, setVersions] = useState<WorkbookVersionSnapshot[]>([]);
  const [loadingVersions, setLoadingVersions] = useState(false);

  const uploadRef = useRef<HTMLInputElement | null>(null);

  const folders = ['All', ...Array.from(new Set(workbooks.map((w) => w.folder)))];

  const filtered = workbooks.filter((wb) => {
    if (folderFilter !== 'All' && wb.folder !== folderFilter) return false;
    if (search.trim()) {
      const q = search.toLowerCase();
      return wb.name.toLowerCase().includes(q) || wb.folder.toLowerCase().includes(q);
    }
    return true;
  });

  const handleUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      if (file.size > 15 * 1024 * 1024) {
        addNotification({ title: 'Upload Rejected', message: 'File exceeds 15 MB limit.', type: 'error' });
        return;
      }
      const buf = await file.arrayBuffer();
      const parsed = parseWorkbookFile(file.name, buf);
      setActiveWorkbook(parsed, false);
      addNotification({ title: 'Uploaded Workbook', message: `Added "${parsed.name}".`, type: 'success' });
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

  const handleOpenVersionHistory = async (wb: WorkbookModel) => {
    setVersionsModalWb(wb);
    setVersions([]);
    if (!user || !cloudStatus.connected) return;
    setLoadingVersions(true);
    try {
      const list = await listWorkbookVersionsCloud(wb.id);
      setVersions(list);
    } catch {
      setVersions([]);
    } finally {
      setLoadingVersions(false);
    }
  };

  const handleRestoreVersion = (snap: WorkbookVersionSnapshot) => {
    if (!versionsModalWb) return;
    const restoredSheets = versionsModalWb.sheets.map((s) => {
      const match = snap.sheets.find((ss) => ss.name === s.name);
      return match ? { ...s, rows: match.rows } : s;
    });
    setActiveWorkbook(
      {
        ...versionsModalWb,
        sheets: restoredSheets,
        versionCount: versionsModalWb.versionCount + 1,
        updatedAt: new Date().toISOString(),
      },
      true,
    );
    setVersionsModalWb(null);
    setActivePage('editor');
    addNotification({
      title: 'Version Restored',
      message: `Restored "${versionsModalWb.name}" to v${snap.versionNumber}.`,
      type: 'success',
    });
  };

  return (
    <div className="space-y-6">
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-5 flex flex-wrap items-center justify-between gap-4">
        <div>
          <h2 className="font-display text-lg font-semibold text-slate-900 dark:text-slate-100">
            Workbook Management Centre
          </h2>
          <p className="text-xs text-slate-500 dark:text-slate-400">
            {cloudStatus.connected && user
              ? 'Workbooks sync to Firestore with version snapshots.'
              : 'Running in local workspace persistence mode. Sign in to sync across devices.'}
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <input ref={uploadRef} type="file" accept=".xlsx,.xls,.csv" onChange={handleUpload} className="hidden" />
          <button
            type="button"
            onClick={() => uploadRef.current?.click()}
            className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800"
          >
            <Upload className="w-3.5 h-3.5" />
            Upload .xlsx / .csv
          </button>
          <button
            type="button"
            onClick={() => createNewWorkbook()}
            className="inline-flex items-center gap-1.5 px-4 py-2 rounded-lg bg-emerald-600 text-white text-xs font-medium hover:bg-emerald-700"
          >
            <FilePlus2 className="w-3.5 h-3.5" />
            New Workbook
          </button>
        </div>
      </div>

      {/* Filters */}
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-1 p-1 bg-slate-100 dark:bg-slate-900 rounded-lg border border-slate-200 dark:border-slate-800">
          {folders.map((f) => (
            <button
              key={f}
              type="button"
              onClick={() => setFolderFilter(f)}
              className={`px-3 py-1 text-xs font-medium rounded-md transition-colors ${
                folderFilter === f
                  ? 'bg-white dark:bg-slate-800 text-slate-900 dark:text-slate-100 shadow-xs'
                  : 'text-slate-600 dark:text-slate-400'
              }`}
            >
              {f}
            </button>
          ))}
        </div>

        <input
          type="text"
          value={search}
          onChange={(e) => setSearch(e.target.value)}
          placeholder="Search workbooks..."
          className="px-3 py-1.5 text-xs rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-800 dark:text-slate-200 w-56"
        />
      </div>

      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl overflow-hidden">
        <div className="overflow-x-auto">
          <table className="w-full text-left text-xs">
            <thead className="bg-slate-50 dark:bg-slate-950/60 text-slate-500 border-b border-slate-200 dark:border-slate-800">
              <tr>
                <th className="py-2.5 px-5">Workbook Name</th>
                <th className="py-2.5 px-3">Folder</th>
                <th className="py-2.5 px-3 text-right">Sheets</th>
                <th className="py-2.5 px-3 text-right">Version</th>
                <th className="py-2.5 px-3 text-right">Last Modified</th>
                <th className="py-2.5 px-5 text-right">Actions</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
              {filtered.map((wb) => {
                const isActive = wb.id === activeWorkbook.id;
                return (
                  <tr key={wb.id} className="hover:bg-slate-50 dark:hover:bg-slate-800/40">
                    <td className="py-3 px-5">
                      <button
                        type="button"
                        onClick={() => {
                          openWorkbookById(wb.id);
                          setActivePage('editor');
                        }}
                        className="font-semibold text-slate-900 dark:text-slate-100 hover:text-emerald-600 text-left"
                      >
                        {wb.name}
                        {isActive && (
                          <span className="ml-2 text-[11px] font-normal text-emerald-600 dark:text-emerald-400">
                            (Active)
                          </span>
                        )}
                      </button>
                    </td>
                    <td className="py-3 px-3 text-slate-500 dark:text-slate-400">
                      <span className="inline-flex items-center gap-1">
                        <Folder className="w-3.5 h-3.5" />
                        {wb.folder}
                      </span>
                    </td>
                    <td className="py-3 px-3 text-right font-mono tabular-nums">{wb.sheets.length}</td>
                    <td className="py-3 px-3 text-right font-mono tabular-nums">v{wb.versionCount}</td>
                    <td className="py-3 px-3 text-right text-slate-500">
                      {new Date(wb.updatedAt).toLocaleDateString()}
                    </td>
                    <td className="py-3 px-5">
                      <div className="flex items-center justify-end gap-2">
                        <button
                          type="button"
                          onClick={() => handleOpenVersionHistory(wb)}
                          title="Version History"
                          className="p-1.5 rounded hover:bg-slate-200 dark:hover:bg-slate-800 text-slate-600 dark:text-slate-300"
                        >
                          <History className="w-3.5 h-3.5" />
                        </button>
                        <button
                          type="button"
                          onClick={() => duplicateWorkbook(wb)}
                          title="Duplicate"
                          className="p-1.5 rounded hover:bg-slate-200 dark:hover:bg-slate-800 text-slate-600 dark:text-slate-300"
                        >
                          <Copy className="w-3.5 h-3.5" />
                        </button>
                        <button
                          type="button"
                          onClick={() => exportWorkbookToXlsx(wb)}
                          title="Download .xlsx"
                          className="p-1.5 rounded hover:bg-slate-200 dark:hover:bg-slate-800 text-slate-600 dark:text-slate-300"
                        >
                          <Download className="w-3.5 h-3.5" />
                        </button>
                        <button
                          type="button"
                          onClick={() => deleteWorkbook(wb.id)}
                          title="Delete"
                          className="p-1.5 rounded hover:bg-rose-100 dark:hover:bg-rose-950/40 text-rose-600"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </div>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>

      {/* Version History Modal */}
      {versionsModalWb && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/60 p-4">
          <div className="w-full max-w-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-6 space-y-4">
            <div className="flex items-center justify-between">
              <h3 className="font-display font-semibold text-base text-slate-900 dark:text-slate-100">
                Version History — {versionsModalWb.name}
              </h3>
              <button
                type="button"
                onClick={() => setVersionsModalWb(null)}
                className="text-xs text-slate-500 hover:text-slate-900 dark:hover:text-slate-100"
              >
                Close
              </button>
            </div>

            {!user ? (
              <p className="text-xs text-slate-500">
                Sign in with Google and save this workbook to record and restore cloud version snapshots.
              </p>
            ) : loadingVersions ? (
              <p className="text-xs text-slate-500">Loading snapshots...</p>
            ) : versions.length === 0 ? (
              <p className="text-xs text-slate-500">
                No cloud snapshots found yet. Click Save in the top toolbar to record v{versionsModalWb.versionCount}.
              </p>
            ) : (
              <div className="max-h-72 overflow-y-auto divide-y divide-slate-100 dark:divide-slate-800 text-xs">
                {versions.map((v) => (
                  <div key={v.id} className="py-3 flex items-center justify-between gap-3">
                    <div>
                      <div className="font-semibold text-slate-900 dark:text-slate-100">
                        Version {v.versionNumber} · {v.summary}
                      </div>
                      <div className="text-slate-500 mt-0.5">
                        {new Date(v.createdAt).toLocaleString()}
                      </div>
                    </div>
                    <button
                      type="button"
                      onClick={() => handleRestoreVersion(v)}
                      className="px-3 py-1 rounded bg-emerald-600 text-white font-medium hover:bg-emerald-700"
                    >
                      Restore
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>
        </div>
      )}
    </div>
  );
};
