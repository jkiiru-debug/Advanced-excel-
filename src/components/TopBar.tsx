import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  Bell,
  ChevronDown,
  LogOut,
  Menu,
  Moon,
  Save,
  Search,
  Sun,
  User as UserIcon,
} from 'lucide-react';
import { useApp } from '../contexts/AppContext';
import type { AppPageId } from '../types/excel';

const PAGE_LABELS: Record<AppPageId, string> = {
  dashboard: 'Dashboard',
  'live-solver': 'Live Auto-Solver',
  assistant: 'AI Spreadsheet Assistant',
  editor: 'Workbook Editor',
  'formula-lab': 'Formula Engineering Lab',
  analytics: 'Data Analytics & Visualization',
  'data-prep': 'Data Prep & QA Auditing',
  automation: 'Automation Centre',
  'engine-10k': '10K Sequential Engine',
  templates: 'Spreadsheet Templates',
  academy: 'Excel Academy',
  history: 'Execution History',
  workbooks: 'My Workbooks',
  collaboration: 'Collaboration & Workspaces',
  settings: 'Settings & Plan',
  admin: 'Administration',
};

interface TopBarProps {
  onOpenMobileMenu: () => void;
  onOpenAuthModal: () => void;
}

export const TopBar: React.FC<TopBarProps> = ({ onOpenMobileMenu, onOpenAuthModal }) => {
  const {
    activePage,
    setActivePage,
    theme,
    toggleTheme,
    globalSearch,
    setGlobalSearch,
    workspaces,
    activeWorkspace,
    switchWorkspace,
    activeWorkbook,
    workbooks,
    openWorkbookById,
    saveCurrentWorkbook,
    isSaving,
    user,
    logout,
    notifications,
    markAllNotificationsRead,
  } = useApp();

  const [showNotifs, setShowNotifs] = useState(false);
  const [showUserMenu, setShowUserMenu] = useState(false);
  const [showSearchResults, setShowSearchResults] = useState(false);
  const searchBlurTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);

  useEffect(() => {
    return () => {
      if (searchBlurTimerRef.current) {
        clearTimeout(searchBlurTimerRef.current);
      }
    };
  }, []);

  const unreadCount = notifications.filter((n) => !n.read).length;

  const searchMatches = useMemo(() => {
    const q = globalSearch.trim().toLowerCase();
    if (!q) return { pages: [], workbooks: [] };
    const pages = (Object.entries(PAGE_LABELS) as [AppPageId, string][])
      .filter(([, label]) => label.toLowerCase().includes(q))
      .slice(0, 5);
    const wbs = workbooks
      .filter((w) => w.name.toLowerCase().includes(q) || w.folder.toLowerCase().includes(q))
      .slice(0, 5);
    return { pages, workbooks: wbs };
  }, [globalSearch, workbooks]);

  return (
    <header className="h-14 bg-white dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 px-4 lg:px-6 flex items-center justify-between gap-4 sticky top-0 z-30">
      <div className="flex items-center gap-3 min-w-0">
        <button
          type="button"
          onClick={onOpenMobileMenu}
          aria-label="Open navigation menu"
          className="lg:hidden p-2 rounded-lg text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800"
        >
          <Menu className="w-5 h-5" />
        </button>

        <div className="flex items-center gap-2 text-sm min-w-0">
          <span className="text-slate-400 dark:text-slate-500 hidden sm:inline whitespace-nowrap">
            {activeWorkspace.name}
          </span>
          <span className="text-slate-300 dark:text-slate-700 hidden sm:inline">/</span>
          <h1 className="font-display font-semibold text-slate-900 dark:text-slate-100 truncate">
            {PAGE_LABELS[activePage]}
          </h1>
        </div>
      </div>

      <div className="relative hidden md:block flex-1 max-w-md">
        <div className="relative">
          <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
          <input
            type="search"
            value={globalSearch}
            onFocus={() => {
              if (searchBlurTimerRef.current) {
                clearTimeout(searchBlurTimerRef.current);
                searchBlurTimerRef.current = null;
              }
              setShowSearchResults(true);
            }}
            onBlur={() => {
              if (searchBlurTimerRef.current) clearTimeout(searchBlurTimerRef.current);
              searchBlurTimerRef.current = setTimeout(() => setShowSearchResults(false), 180);
            }}
            onChange={(e) => {
              setGlobalSearch(e.target.value);
              setShowSearchResults(true);
            }}
            placeholder="Search workbooks, modules, or tools..."
            className="w-full pl-9 pr-3 py-1.5 text-sm bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800 rounded-lg text-slate-900 dark:text-slate-100 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-emerald-600"
          />
        </div>
        {showSearchResults && globalSearch.trim() !== '' && (
          <div className="absolute left-0 right-0 mt-1.5 bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-lg shadow-lg p-2 z-50 space-y-2">
            {searchMatches.pages.length === 0 && searchMatches.workbooks.length === 0 ? (
              <p className="text-xs text-slate-500 px-2 py-1.5">No matching modules or workbooks.</p>
            ) : (
              <>
                {searchMatches.pages.map(([id, label]) => (
                  <button
                    key={id}
                    type="button"
                    onMouseDown={() => {
                      setActivePage(id);
                      setGlobalSearch('');
                    }}
                    className="w-full text-left px-2.5 py-1.5 rounded-md text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center justify-between"
                  >
                    <span>{label}</span>
                    <span className="text-slate-400">Module</span>
                  </button>
                ))}
                {searchMatches.workbooks.map((wb) => (
                  <button
                    key={wb.id}
                    type="button"
                    onMouseDown={() => {
                      openWorkbookById(wb.id);
                      setActivePage('editor');
                      setGlobalSearch('');
                    }}
                    className="w-full text-left px-2.5 py-1.5 rounded-md text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center justify-between"
                  >
                    <span className="truncate">{wb.name}</span>
                    <span className="text-slate-400">{wb.folder}</span>
                  </button>
                ))}
              </>
            )}
          </div>
        )}
      </div>

      <div className="flex items-center gap-2 shrink-0">
        <select
          aria-label="Active Workspace"
          value={activeWorkspace.id}
          onChange={(e) => switchWorkspace(e.target.value)}
          className="hidden xl:block text-xs font-medium bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800 rounded-lg px-2.5 py-1.5 text-slate-700 dark:text-slate-200 focus:outline-none focus:ring-2 focus:ring-emerald-600 max-w-[160px]"
        >
          {workspaces.map((ws) => (
            <option key={ws.id} value={ws.id}>
              {ws.name}
            </option>
          ))}
        </select>

        {activeWorkbook && (
          <button
            type="button"
            onClick={() => saveCurrentWorkbook('Toolbar save')}
            disabled={isSaving}
            title="Save active workbook"
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-emerald-600 text-white text-xs font-medium hover:bg-emerald-700 disabled:opacity-60 transition-colors whitespace-nowrap shrink-0"
          >
            <Save className="w-3.5 h-3.5" />
            <span>{isSaving ? 'Saving...' : 'Save'}</span>
          </button>
        )}

        <button
          type="button"
          onClick={toggleTheme}
          aria-label={theme === 'dark' ? 'Switch to light theme' : 'Switch to dark theme'}
          className="p-2 rounded-lg text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors"
        >
          {theme === 'dark' ? <Sun className="w-4 h-4" /> : <Moon className="w-4 h-4" />}
        </button>

        <div className="relative">
          <button
            type="button"
            onClick={() => {
              setShowNotifs((v) => !v);
              setShowUserMenu(false);
            }}
            aria-label="Notifications"
            className="p-2 rounded-lg text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 relative"
          >
            <Bell className="w-4 h-4" />
            {unreadCount > 0 && (
              <span className="absolute top-1.5 right-1.5 w-2 h-2 rounded-full bg-emerald-600" />
            )}
          </button>
          {showNotifs && (
            <div className="absolute right-0 mt-2 w-80 bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl shadow-lg p-3 z-50">
              <div className="flex items-center justify-between pb-2 mb-2 border-b border-slate-200 dark:border-slate-800">
                <span className="text-xs font-semibold text-slate-900 dark:text-slate-100">
                  Notifications ({unreadCount} unread)
                </span>
                {notifications.length > 0 && (
                  <button
                    type="button"
                    onClick={markAllNotificationsRead}
                    className="text-xs text-emerald-600 dark:text-emerald-400 hover:underline"
                  >
                    Mark all read
                  </button>
                )}
              </div>
              <div className="max-h-64 overflow-y-auto space-y-2">
                {notifications.length === 0 ? (
                  <p className="text-xs text-slate-500 py-4 text-center">No notifications yet.</p>
                ) : (
                  notifications.slice(0, 10).map((n) => (
                    <div
                      key={n.id}
                      className={`p-2 rounded-lg text-xs border ${
                        n.read
                          ? 'border-slate-100 dark:border-slate-800 text-slate-500'
                          : 'border-emerald-200 dark:border-emerald-900/50 bg-emerald-50/40 dark:bg-emerald-950/20 text-slate-800 dark:text-slate-200'
                      }`}
                    >
                      <div className="font-semibold">{n.title}</div>
                      <div className="mt-0.5 text-slate-600 dark:text-slate-400">{n.message}</div>
                    </div>
                  ))
                )}
              </div>
            </div>
          )}
        </div>

        {user ? (
          <div className="relative">
            <button
              type="button"
              onClick={() => {
                setShowUserMenu((v) => !v);
                setShowNotifs(false);
              }}
              className="flex items-center gap-2 pl-2 pr-2.5 py-1 rounded-lg border border-slate-200 dark:border-slate-800 hover:bg-slate-50 dark:hover:bg-slate-800 text-xs font-medium text-slate-800 dark:text-slate-200"
            >
              <span className="w-6 h-6 rounded-full bg-emerald-600 text-white flex items-center justify-center text-xs font-semibold">
                {(user.displayName || user.email || 'U').charAt(0).toUpperCase()}
              </span>
              <span className="hidden sm:inline max-w-[110px] truncate">
                {user.displayName || user.email?.split('@')[0]}
              </span>
              <ChevronDown className="w-3.5 h-3.5 text-slate-400" />
            </button>
            {showUserMenu && (
              <div className="absolute right-0 mt-2 w-56 bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl shadow-lg p-2 z-50 space-y-1">
                <div className="px-2.5 py-1.5 border-b border-slate-200 dark:border-slate-800">
                  <div className="text-xs font-semibold text-slate-900 dark:text-slate-100 truncate">
                    {user.displayName || 'Account'}
                  </div>
                  <div className="text-xs text-slate-500 truncate">{user.email}</div>
                </div>
                <button
                  type="button"
                  onClick={() => {
                    setActivePage('settings');
                    setShowUserMenu(false);
                  }}
                  className="w-full text-left px-2.5 py-1.5 rounded-lg text-xs text-slate-700 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800"
                >
                  Account & Plan Settings
                </button>
                <button
                  type="button"
                  onClick={() => {
                    logout();
                    setShowUserMenu(false);
                  }}
                  className="w-full text-left px-2.5 py-1.5 rounded-lg text-xs text-rose-600 dark:text-rose-400 hover:bg-rose-50 dark:hover:bg-rose-950/30 flex items-center gap-2"
                >
                  <LogOut className="w-3.5 h-3.5" />
                  Sign Out
                </button>
              </div>
            )}
          </div>
        ) : (
          <button
            type="button"
            onClick={onOpenAuthModal}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-800 dark:text-slate-100 hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap shrink-0"
          >
            <UserIcon className="w-3.5 h-3.5" />
            <span>Sign In</span>
          </button>
        )}
      </div>
    </header>
  );
};
