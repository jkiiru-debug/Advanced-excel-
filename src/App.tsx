import React, { useState } from 'react';
import { AppProvider, useApp } from './contexts/AppContext';
import { ErrorBoundary } from './components/ErrorBoundary';
import { Sidebar } from './components/Sidebar';
import { TopBar } from './components/TopBar';
import { AuthModal } from './components/AuthModal';
import { DashboardPage } from './pages/DashboardPage';
import { LiveSolverPage } from './pages/LiveSolverPage';
import { AssistantPage } from './pages/AssistantPage';
import { EditorPage } from './pages/EditorPage';
import { FormulaLabPage } from './pages/FormulaLabPage';
import { AnalyticsPage } from './pages/AnalyticsPage';
import { DataPrepAndQAPage } from './pages/DataPrepAndQAPage';
import { AutomationPage } from './pages/AutomationPage';
import { Engine10kPage } from './pages/Engine10kPage';
import { TemplatesPage } from './pages/TemplatesPage';
import { AcademyPage } from './pages/AcademyPage';
import { HistoryPage } from './pages/HistoryPage';
import { WorkbooksPage } from './pages/WorkbooksPage';
import { CollaborationPage } from './pages/CollaborationPage';
import { SettingsPage } from './pages/SettingsPage';
import { AdminPage } from './pages/AdminPage';

const WorkspaceShell: React.FC = () => {
  const { activePage } = useApp();
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);
  const [authModalOpen, setAuthModalOpen] = useState(false);

  const renderPage = () => {
    switch (activePage) {
      case 'dashboard':
        return <DashboardPage />;
      case 'live-solver':
        return <LiveSolverPage />;
      case 'assistant':
        return <AssistantPage />;
      case 'editor':
        return <EditorPage />;
      case 'formula-lab':
        return <FormulaLabPage />;
      case 'analytics':
        return <AnalyticsPage />;
      case 'data-prep':
        return <DataPrepAndQAPage />;
      case 'automation':
        return <AutomationPage />;
      case 'engine-10k':
        return <Engine10kPage />;
      case 'templates':
        return <TemplatesPage />;
      case 'academy':
        return <AcademyPage />;
      case 'history':
        return <HistoryPage />;
      case 'workbooks':
        return <WorkbooksPage />;
      case 'collaboration':
        return <CollaborationPage />;
      case 'settings':
        return <SettingsPage />;
      case 'admin':
        return <AdminPage />;
      default:
        return <DashboardPage />;
    }
  };

  return (
    <div className="min-h-screen flex bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100">
      <Sidebar mobileOpen={mobileMenuOpen} onCloseMobile={() => setMobileMenuOpen(false)} />
      <div className="flex-1 flex flex-col min-w-0">
        <TopBar
          onOpenMobileMenu={() => setMobileMenuOpen(true)}
          onOpenAuthModal={() => setAuthModalOpen(true)}
        />
        <main className="flex-1 p-4 lg:p-6 max-w-[1600px] w-full mx-auto">
          {renderPage()}
        </main>
      </div>
      <AuthModal open={authModalOpen} onClose={() => setAuthModalOpen(false)} />
    </div>
  );
};

export default function App() {
  return (
    <ErrorBoundary>
      <AppProvider>
        <WorkspaceShell />
      </AppProvider>
    </ErrorBoundary>
  );
}
