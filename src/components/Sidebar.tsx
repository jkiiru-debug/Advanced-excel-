import React from 'react';
import {
  Activity,
  BarChart3,
  BookOpen,
  Bot,
  CheckCircle2,
  Cpu,
  FileSpreadsheet,
  FolderKanban,
  FunctionSquare,
  GraduationCap,
  History,
  LayoutDashboard,
  Settings,
  ShieldCheck,
  Sparkles,
  Users,
  X,
} from 'lucide-react';
import { useApp } from '../contexts/AppContext';
import type { AppPageId } from '../types/excel';

interface NavGroup {
  label: string;
  items: Array<{
    id: AppPageId;
    label: string;
    icon: React.ComponentType<{ className?: string }>;
    adminOnly?: boolean;
  }>;
}

const NAV_GROUPS: NavGroup[] = [
  {
    label: 'Workspace',
    items: [
      { id: 'dashboard', label: 'Dashboard', icon: LayoutDashboard },
      { id: 'live-solver', label: 'Live Auto-Solver', icon: Sparkles },
      { id: 'assistant', label: 'AI Spreadsheet Assistant', icon: Bot },
      { id: 'editor', label: 'Workbook Editor', icon: FileSpreadsheet },
      { id: 'workbooks', label: 'My Workbooks', icon: FolderKanban },
    ],
  },
  {
    label: 'Engineering & Data',
    items: [
      { id: 'formula-lab', label: 'Formula Lab', icon: FunctionSquare },
      { id: 'analytics', label: 'Data Analytics', icon: BarChart3 },
      { id: 'data-prep', label: 'Data Prep & QA Audit', icon: CheckCircle2 },
      { id: 'automation', label: 'Automation Centre', icon: Cpu },
    ],
  },
  {
    label: 'Scale & Learning',
    items: [
      { id: 'engine-10k', label: '10K Sequential Engine', icon: Activity },
      { id: 'templates', label: 'Spreadsheet Templates', icon: BookOpen },
      { id: 'academy', label: 'Excel Academy', icon: GraduationCap },
      { id: 'history', label: 'Execution History', icon: History },
    ],
  },
  {
    label: 'Organization',
    items: [
      { id: 'collaboration', label: 'Collaboration', icon: Users },
      { id: 'settings', label: 'Settings', icon: Settings },
      { id: 'admin', label: 'Administration', icon: ShieldCheck, adminOnly: true },
    ],
  },
];

interface SidebarProps {
  mobileOpen: boolean;
  onCloseMobile: () => void;
}

export const Sidebar: React.FC<SidebarProps> = ({ mobileOpen, onCloseMobile }) => {
  const { activePage, setActivePage, isAdmin, activeWorkspace, currentPlan } = useApp();

  const handleNav = (id: AppPageId) => {
    setActivePage(id);
    onCloseMobile();
  };

  const sidebarContent = (
    <div className="flex flex-col h-full bg-white dark:bg-slate-900 border-r border-slate-200 dark:border-slate-800 w-64 shrink-0">
      <div className="h-14 px-5 flex items-center justify-between border-b border-slate-200 dark:border-slate-800">
        <button
          type="button"
          onClick={() => handleNav('dashboard')}
          className="flex items-center gap-2.5 text-left focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-600 rounded-md"
        >
          <span className="w-7 h-7 rounded-md bg-emerald-600 text-white flex items-center justify-center font-display font-bold text-sm">
            S
          </span>
          <span className="font-display font-bold text-base tracking-tight text-slate-900 dark:text-slate-100 whitespace-nowrap">
            SheetCraft Studio
          </span>
        </button>
        <button
          type="button"
          onClick={onCloseMobile}
          aria-label="Close navigation menu"
          className="lg:hidden p-1.5 rounded-md text-slate-500 hover:text-slate-900 dark:hover:text-slate-100"
        >
          <X className="w-4 h-4" />
        </button>
      </div>

      <nav className="flex-1 overflow-y-auto px-3 py-4 space-y-5" aria-label="Primary Navigation">
        {NAV_GROUPS.map((group) => {
          const visibleItems = group.items.filter((item) => !item.adminOnly || isAdmin);
          if (visibleItems.length === 0) return null;
          return (
            <div key={group.label}>
              <p className="px-3 mb-1.5 text-xs font-medium text-slate-400 dark:text-slate-500">
                {group.label}
              </p>
              <div className="space-y-0.5">
                {visibleItems.map((item) => {
                  const Icon = item.icon;
                  const active = activePage === item.id;
                  return (
                    <button
                      key={item.id}
                      type="button"
                      onClick={() => handleNav(item.id)}
                      className={`w-full flex items-center gap-2.5 px-3 py-2 rounded-lg text-sm font-medium transition-colors whitespace-nowrap ${
                        active
                          ? 'bg-emerald-50 dark:bg-emerald-950/60 text-emerald-700 dark:text-emerald-300'
                          : 'text-slate-600 dark:text-slate-400 hover:bg-slate-100 dark:hover:bg-slate-800/70 hover:text-slate-900 dark:hover:text-slate-100'
                      }`}
                    >
                      <Icon className="w-4 h-4 shrink-0" />
                      <span className="truncate">{item.label}</span>
                    </button>
                  );
                })}
              </div>
            </div>
          );
        })}
      </nav>

      <div className="p-4 border-t border-slate-200 dark:border-slate-800 text-xs text-slate-500 dark:text-slate-400 space-y-1">
        <div className="font-medium text-slate-800 dark:text-slate-200 truncate">
          {activeWorkspace.name}
        </div>
        <div className="flex items-center gap-1.5">
          <span className="capitalize">{currentPlan} Plan</span>
          <span aria-hidden="true">·</span>
          <span className="capitalize">{activeWorkspace.type}</span>
        </div>
      </div>
    </div>
  );

  return (
    <>
      <aside className="hidden lg:flex h-screen sticky top-0">{sidebarContent}</aside>
      {mobileOpen && (
        <div className="fixed inset-0 z-50 lg:hidden flex">
          <div
            className="fixed inset-0 bg-slate-950/50"
            onClick={onCloseMobile}
            aria-hidden="true"
          />
          <div className="relative z-10 flex h-full">{sidebarContent}</div>
        </div>
      )}
    </>
  );
};
