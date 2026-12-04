import React, { createContext, useCallback, useContext, useEffect, useRef, useState } from 'react';
import {
  createUserWithEmailAndPassword,
  GoogleAuthProvider,
  onAuthStateChanged,
  sendEmailVerification,
  sendPasswordResetEmail,
  signInWithEmailAndPassword,
  signInWithPopup,
  signOut,
  updateProfile,
  type User,
} from 'firebase/auth';
import { auth, firebaseConfigured, testConnection } from '../firebase';
import type {
  AIProviderId,
  AppNotification,
  AppPageId,
  AutomationScriptRecord,
  ExecutionRunRecord,
  StepExecutionSessionRecord,
  SubscriptionPlanId,
  UserProfileRecord,
  WorkbookModel,
  WorkspaceRecord,
} from '../types/excel';
import { WORKBOOK_PRESETS } from '../utils/presets';
import {
  bootstrapUserAndPersonalWorkspace,
  createWorkspaceCloud,
  deleteWorkbookCloud,
  listExecutionRunsCloud,
  listUserWorkbooksCloud,
  loadLocalAutomations,
  loadLocalRuns,
  loadLocalWorkbooks,
  saveAutomationCloud,
  saveExecutionRunCloud,
  saveLocalAutomations,
  saveLocalRuns,
  saveLocalWorkbooks,
  saveWorkbookCloud,
  updateUserThemeCloud,
} from '../services/cloudStorage';
import {
  deleteStepSessionRecord,
  loadSavedStepSessions,
  saveStepSessionRecord,
} from '../services/StepExecutionEngine';
import { apiRequest } from '../utils/apiClient';

export interface ServerHealthInfo {
  status: string;
  uptimeSeconds: number;
  firebase: {
    configured: boolean;
    projectId: string | null;
    firestoreDatabaseId: string | null;
  };
  ai: {
    geminiConfigured: boolean;
    geminiModels: string[];
    defaultGeminiModel: string;
    openaiCompatibleConfigured: boolean;
    openaiCompatibleModel: string | null;
  };
}

interface AppContextValue {
  // Navigation & Theme
  activePage: AppPageId;
  setActivePage: (page: AppPageId) => void;
  theme: 'light' | 'dark';
  toggleTheme: () => void;
  globalSearch: string;
  setGlobalSearch: (q: string) => void;

  // Auth & Profile
  user: User | null;
  authReady: boolean;
  userProfile: UserProfileRecord | null;
  isAdmin: boolean;
  cloudStatus: { configured: boolean; connected: boolean; message: string };
  signInWithGoogle: () => Promise<void>;
  signInWithEmail: (email: string, pass: string) => Promise<void>;
  registerWithEmail: (name: string, email: string, pass: string) => Promise<void>;
  sendPasswordReset: (email: string) => Promise<void>;
  logout: () => Promise<void>;

  // Workspaces
  workspaces: WorkspaceRecord[];
  activeWorkspace: WorkspaceRecord;
  switchWorkspace: (id: string) => void;
  createWorkspace: (name: string, type: 'personal' | 'organization') => Promise<void>;

  // Workbooks & Undo/Redo
  workbooks: WorkbookModel[];
  activeWorkbook: WorkbookModel;
  setActiveWorkbook: (wb: WorkbookModel, recordUndo?: boolean) => void;
  openWorkbookById: (id: string) => void;
  saveCurrentWorkbook: (summary?: string) => Promise<void>;
  createNewWorkbook: (name?: string, folder?: string) => void;
  duplicateWorkbook: (wb: WorkbookModel) => void;
  deleteWorkbook: (id: string) => Promise<void>;
  undoWorkbook: () => void;
  redoWorkbook: () => void;
  canUndo: boolean;
  canRedo: boolean;
  isSaving: boolean;

  // AI & Server
  aiProvider: AIProviderId;
  setAiProvider: (p: AIProviderId) => void;
  aiModel: string;
  setAiModel: (m: string) => void;
  serverHealth: ServerHealthInfo | null;
  aiRequestsSession: number;
  incrementAiUsage: () => void;
  currentPlan: SubscriptionPlanId;

  // Runs & Automations
  executionRuns: ExecutionRunRecord[];
  recordExecutionRun: (run: ExecutionRunRecord) => Promise<void>;
  automations: AutomationScriptRecord[];
  saveAutomationRecord: (item: AutomationScriptRecord) => Promise<void>;

  // Notifications & Formula Lab / Step-by-Step Tutor handoff
  notifications: AppNotification[];
  addNotification: (n: Omit<AppNotification, 'id' | 'createdAt' | 'read'>) => void;
  markAllNotificationsRead: () => void;
  formulaLabPrefill: string;
  setFormulaLabPrefill: (text: string) => void;
  stepSessions: StepExecutionSessionRecord[];
  saveStepSession: (session: StepExecutionSessionRecord, recordCloudRun?: boolean) => Promise<void>;
  removeStepSession: (sessionId: string) => void;
  replaySessionRequest: StepExecutionSessionRecord | null;
  openStepSessionReplay: (session: StepExecutionSessionRecord) => void;
  clearReplaySessionRequest: () => void;
  assistantPrefillQuestion: string;
  setAssistantPrefillQuestion: (q: string) => void;
}

const AppContext = createContext<AppContextValue | null>(null);

const THEME_KEY = 'sheetcraft_theme_v2';

function createDefaultWorkspace(): WorkspaceRecord {
  const now = new Date().toISOString();
  return {
    id: 'ws_personal',
    name: 'Personal Workspace',
    type: 'personal',
    ownerId: 'local_user',
    plan: 'free',
    createdAt: now,
    updatedAt: now,
  };
}

export const AppProvider: React.FC<{ children: React.ReactNode }> = ({ children }) => {
  const [activePage, setActivePage] = useState<AppPageId>(() => {
    if (typeof window !== 'undefined' && window.location.pathname === '/live-solver') {
      return 'live-solver';
    }
    return 'dashboard';
  });
  const [theme, setTheme] = useState<'light' | 'dark'>(() => {
    const saved = localStorage.getItem(THEME_KEY);
    return saved === 'dark' ? 'dark' : 'light';
  });
  const [globalSearch, setGlobalSearch] = useState('');

  const [user, setUser] = useState<User | null>(null);
  const [authReady, setAuthReady] = useState(!firebaseConfigured);
  const [userProfile, setUserProfile] = useState<UserProfileRecord | null>(null);
  const [cloudStatus, setCloudStatus] = useState({
    configured: firebaseConfigured,
    connected: false,
    message: firebaseConfigured ? 'Connecting to Firestore...' : 'Local mode (Firebase not configured)',
  });

  const [workspaces, setWorkspaces] = useState<WorkspaceRecord[]>([createDefaultWorkspace()]);
  const [activeWorkspaceId, setActiveWorkspaceId] = useState<string>('ws_personal');

  const [workbooks, setWorkbooks] = useState<WorkbookModel[]>(() => {
    const local = loadLocalWorkbooks();
    if (local.length > 0) return local;
    return [WORKBOOK_PRESETS[0].buildWorkbook(), WORKBOOK_PRESETS[1].buildWorkbook()];
  });
  const [activeWorkbookId, setActiveWorkbookId] = useState<string>(() => workbooks[0]?.id || '');
  const [undoStack, setUndoStack] = useState<WorkbookModel[]>([]);
  const [redoStack, setRedoStack] = useState<WorkbookModel[]>([]);
  const [isSaving, setIsSaving] = useState(false);

  const [aiProvider, setAiProvider] = useState<AIProviderId>('gemini');
  const [aiModel, setAiModel] = useState<string>('gemini-4-hydrogen');
  const [serverHealth, setServerHealth] = useState<ServerHealthInfo | null>(null);
  const [aiRequestsSession, setAiRequestsSession] = useState(0);

  const [executionRuns, setExecutionRuns] = useState<ExecutionRunRecord[]>(() => loadLocalRuns());
  const [automations, setAutomations] = useState<AutomationScriptRecord[]>(() => loadLocalAutomations());
  const [notifications, setNotifications] = useState<AppNotification[]>([]);
  const [formulaLabPrefill, setFormulaLabPrefill] = useState('');
  const [stepSessions, setStepSessions] = useState<StepExecutionSessionRecord[]>(() => loadSavedStepSessions());
  const [replaySessionRequest, setReplaySessionRequest] = useState<StepExecutionSessionRecord | null>(null);
  const [assistantPrefillQuestion, setAssistantPrefillQuestion] = useState('');

  const addNotification = useCallback((n: Omit<AppNotification, 'id' | 'createdAt' | 'read'>) => {
    setNotifications((prev) => [
      {
        id: `notif_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
        createdAt: new Date().toISOString(),
        read: false,
        ...n,
      },
      ...prev.slice(0, 29),
    ]);
  }, []);

  const markAllNotificationsRead = useCallback(() => {
    setNotifications((prev) => prev.map((n) => ({ ...n, read: true })));
  }, []);

  // Sync Tailwind dark class on <html>
  useEffect(() => {
    const root = document.documentElement;
    if (theme === 'dark') {
      root.classList.add('dark');
    } else {
      root.classList.remove('dark');
    }
    localStorage.setItem(THEME_KEY, theme);
  }, [theme]);

  const toggleTheme = useCallback(() => {
    setTheme((prev) => {
      const next = prev === 'light' ? 'dark' : 'light';
      if (user) {
        updateUserThemeCloud(user.uid, next);
      }
      return next;
    });
  }, [user]);

  // Fetch server health & test Firestore connection on mount
  useEffect(() => {
    apiRequest<ServerHealthInfo>('/api/health')
      .then((info) => setServerHealth(info))
      .catch(() => {
        // Server health fallback
      });

    testConnection().then((res) => {
      setCloudStatus({
        configured: firebaseConfigured,
        connected: res.ok,
        message: res.message,
      });
    });
  }, []);

  const themeRef = useRef(theme);
  themeRef.current = theme;
  const authSeqRef = useRef(0);

  // Firebase Auth listener
  useEffect(() => {
    if (!auth || !firebaseConfigured) {
      setAuthReady(true);
      return;
    }

    let isMounted = true;
    const unsub = onAuthStateChanged(auth, async (fbUser) => {
      const seq = ++authSeqRef.current;
      if (!isMounted) return;
      setUser(fbUser);
      setAuthReady(true);

      if (fbUser) {
        try {
          const { profile, workspaces: userWs } = await bootstrapUserAndPersonalWorkspace(fbUser, themeRef.current);
          if (!isMounted || seq !== authSeqRef.current) return;
          setUserProfile(profile);
          if (userWs.length > 0) {
            setWorkspaces(userWs);
            setActiveWorkspaceId(profile.activeWorkspaceId || userWs[0].id);
          }

          const [cloudWbs, cloudRuns] = await Promise.all([
            listUserWorkbooksCloud(fbUser.uid),
            listExecutionRunsCloud(fbUser.uid),
          ]);
          if (!isMounted || seq !== authSeqRef.current) return;

          if (cloudWbs.length > 0) {
            setWorkbooks((prev) => {
              const cloudIds = new Set(cloudWbs.map((w) => w.id));
              const localOnly = prev.filter((w) => !cloudIds.has(w.id));
              const merged = [...cloudWbs, ...localOnly];
              saveLocalWorkbooks(merged);
              return merged;
            });
            setActiveWorkbookId(cloudWbs[0].id);
          }

          if (cloudRuns.length > 0) {
            setExecutionRuns(cloudRuns);
            saveLocalRuns(cloudRuns);
          }
        } catch (err) {
          if (!isMounted || seq !== authSeqRef.current) return;
          addNotification({
            title: 'Cloud Sync Notice',
            message: err instanceof Error ? err.message : 'Could not load cloud profile.',
            type: 'warning',
          });
        }
      } else {
        setUserProfile(null);
        setWorkspaces([createDefaultWorkspace()]);
        setActiveWorkspaceId('ws_personal');
      }
    });

    return () => {
      isMounted = false;
      unsub();
    };
  }, [addNotification]);

  const signInWithGoogle = useCallback(async () => {
    if (!auth) {
      throw new Error('Firebase Authentication is not configured.');
    }
    const provider = new GoogleAuthProvider();
    await signInWithPopup(auth, provider);
    addNotification({
      title: 'Signed In',
      message: 'Connected with Google account.',
      type: 'success',
    });
  }, [addNotification]);

  const signInWithEmail = useCallback(async (email: string, pass: string) => {
    if (!auth) throw new Error('Firebase Authentication is not configured.');
    await signInWithEmailAndPassword(auth, email, pass);
  }, []);

  const registerWithEmail = useCallback(async (name: string, email: string, pass: string) => {
    if (!auth) throw new Error('Firebase Authentication is not configured.');
    const cred = await createUserWithEmailAndPassword(auth, email, pass);
    if (name.trim()) {
      await updateProfile(cred.user, { displayName: name.trim() });
    }
    await sendEmailVerification(cred.user);
    addNotification({
      title: 'Verification Email Sent',
      message: 'Please verify your email address before writing to cloud storage.',
      type: 'info',
    });
  }, [addNotification]);

  const sendPasswordReset = useCallback(async (email: string) => {
    if (!auth) throw new Error('Firebase Authentication is not configured.');
    await sendPasswordResetEmail(auth, email);
    addNotification({
      title: 'Password Reset Sent',
      message: `Reset instructions dispatched to ${email}.`,
      type: 'info',
    });
  }, [addNotification]);

  const logout = useCallback(async () => {
    if (!auth) return;
    await signOut(auth);
    addNotification({
      title: 'Signed Out',
      message: 'Switched back to local workspace mode.',
      type: 'info',
    });
  }, [addNotification]);

  const activeWorkspace = workspaces.find((w) => w.id === activeWorkspaceId) || workspaces[0];
  const activeWorkbook = workbooks.find((w) => w.id === activeWorkbookId) || workbooks[0];

  const setActiveWorkbook = useCallback(
    (wb: WorkbookModel, recordUndo = true) => {
      setWorkbooks((prev) => {
        const current = prev.find((item) => item.id === wb.id);
        if (recordUndo && current) {
          setUndoStack((u) => [...u.slice(-24), current]);
          setRedoStack([]);
        }
        const exists = prev.some((item) => item.id === wb.id);
        const updated = exists ? prev.map((item) => (item.id === wb.id ? wb : item)) : [wb, ...prev];
        saveLocalWorkbooks(updated);
        return updated;
      });
      setActiveWorkbookId(wb.id);
    },
    [],
  );

  const openWorkbookById = useCallback((id: string) => {
    setActiveWorkbookId(id);
    setUndoStack([]);
    setRedoStack([]);
  }, []);

  const undoWorkbook = useCallback(() => {
    setUndoStack((prev) => {
      if (prev.length === 0 || !activeWorkbook) return prev;
      const previousState = prev[prev.length - 1];
      setRedoStack((r) => [...r, activeWorkbook]);
      setWorkbooks((wbs) => {
        const next = wbs.map((w) => (w.id === previousState.id ? previousState : w));
        saveLocalWorkbooks(next);
        return next;
      });
      return prev.slice(0, -1);
    });
  }, [activeWorkbook]);

  const redoWorkbook = useCallback(() => {
    setRedoStack((prev) => {
      if (prev.length === 0 || !activeWorkbook) return prev;
      const nextState = prev[prev.length - 1];
      setUndoStack((u) => [...u, activeWorkbook]);
      setWorkbooks((wbs) => {
        const next = wbs.map((w) => (w.id === nextState.id ? nextState : w));
        saveLocalWorkbooks(next);
        return next;
      });
      return prev.slice(0, -1);
    });
  }, [activeWorkbook]);

  const saveCurrentWorkbook = useCallback(
    async (summary = 'Manual save') => {
      if (!activeWorkbook) return;
      setIsSaving(true);
      try {
        let updated = {
          ...activeWorkbook,
          workspaceId: activeWorkspace.id,
          updatedAt: new Date().toISOString(),
        };
        if (user && user.emailVerified && firebaseConfigured) {
          updated = await saveWorkbookCloud(updated, user.uid, summary);
          addNotification({
            title: 'Saved to Cloud',
            message: `"${updated.name}" (v${updated.versionCount}) synced to Firestore.`,
            type: 'success',
          });
        } else {
          updated = { ...updated, versionCount: updated.versionCount + 1 };
          addNotification({
            title: 'Saved Locally',
            message: user && !user.emailVerified
              ? `"${updated.name}" saved locally. Verify your email to enable cloud sync.`
              : `"${updated.name}" saved to browser workspace.`,
            type: 'info',
          });
        }
        setWorkbooks((prev) => {
          const next = prev.map((w) => (w.id === updated.id ? updated : w));
          saveLocalWorkbooks(next);
          return next;
        });
      } catch (err) {
        addNotification({
          title: 'Save Failed',
          message: err instanceof Error ? err.message : 'Could not persist workbook changes.',
          type: 'error',
        });
      } finally {
        setIsSaving(false);
      }
    },
    [activeWorkbook, activeWorkspace.id, user, addNotification],
  );

  const createNewWorkbook = useCallback(
    (name = 'Untitled Workbook', folder = 'General') => {
      const now = new Date().toISOString();
      const wb: WorkbookModel = {
        id: `wb_${Date.now()}`,
        name,
        folder,
        description: 'New blank spreadsheet workbook',
        workspaceId: activeWorkspace.id,
        ownerId: user?.uid || 'local_user',
        activeSheet: 'Sheet1',
        sheets: [
          {
            id: `sheet_${Date.now()}`,
            name: 'Sheet1',
            rows: Array.from({ length: 30 }, () => Array.from({ length: 12 }, () => null)),
            colWidths: {},
            rowHeights: {},
            cellStyles: {},
            frozenRows: 1,
            frozenCols: 0,
          },
        ],
        editorIds: [],
        viewerIds: [],
        versionCount: 1,
        createdAt: now,
        updatedAt: now,
      };
      setWorkbooks((prev) => {
        const next = [wb, ...prev];
        saveLocalWorkbooks(next);
        return next;
      });
      setActiveWorkbookId(wb.id);
      setActivePage('editor');
    },
    [activeWorkspace.id, user?.uid],
  );

  const duplicateWorkbook = useCallback(
    (wb: WorkbookModel) => {
      const now = new Date().toISOString();
      const copy: WorkbookModel = {
        ...JSON.parse(JSON.stringify(wb)),
        id: `wb_${Date.now()}`,
        name: `${wb.name} (Copy)`,
        ownerId: user?.uid || 'local_user',
        workspaceId: activeWorkspace.id,
        versionCount: 1,
        createdAt: now,
        updatedAt: now,
      };
      setWorkbooks((prev) => {
        const next = [copy, ...prev];
        saveLocalWorkbooks(next);
        return next;
      });
      setActiveWorkbookId(copy.id);
      addNotification({
        title: 'Workbook Duplicated',
        message: `Created "${copy.name}".`,
        type: 'success',
      });
    },
    [activeWorkspace.id, user?.uid, addNotification],
  );

  const deleteWorkbook = useCallback(
    async (id: string) => {
      try {
        if (user && user.emailVerified && firebaseConfigured) {
          await deleteWorkbookCloud(id);
        }
        setWorkbooks((prev) => {
          const filtered = prev.filter((w) => w.id !== id);
          const finalList = filtered.length > 0 ? filtered : [WORKBOOK_PRESETS[0].buildWorkbook()];
          saveLocalWorkbooks(finalList);
          if (activeWorkbookId === id) {
            setActiveWorkbookId(finalList[0].id);
          }
          return finalList;
        });
        addNotification({
          title: 'Workbook Deleted',
          message: 'Removed workbook from workspace.',
          type: 'info',
        });
      } catch (err) {
        addNotification({
          title: 'Delete Failed',
          message: err instanceof Error ? err.message : 'Could not delete workbook.',
          type: 'error',
        });
      }
    },
    [user, activeWorkbookId, addNotification],
  );

  const switchWorkspace = useCallback((id: string) => {
    setActiveWorkspaceId(id);
  }, []);

  const createWorkspace = useCallback(
    async (name: string, type: 'personal' | 'organization') => {
      try {
        const uid = user?.uid || 'local_user';
        const displayName = user?.displayName || 'Workspace Owner';
        const ws = await createWorkspaceCloud(uid, displayName, name, type);
        setWorkspaces((prev) => [...prev, ws]);
        setActiveWorkspaceId(ws.id);
        addNotification({
          title: 'Workspace Created',
          message: `Switched to "${ws.name}".`,
          type: 'success',
        });
      } catch (err) {
        addNotification({
          title: 'Workspace Creation Failed',
          message: err instanceof Error ? err.message : 'Could not create workspace.',
          type: 'error',
        });
      }
    },
    [user, addNotification],
  );

  const recordExecutionRun = useCallback(
    async (run: ExecutionRunRecord) => {
      setExecutionRuns((prev) => {
        const exists = prev.some((r) => r.id === run.id);
        const next = exists ? prev.map((r) => (r.id === run.id ? run : r)) : [run, ...prev];
        saveLocalRuns(next);
        return next;
      });
      if (user && user.emailVerified && firebaseConfigured) {
        await saveExecutionRunCloud({ ...run, ownerId: user.uid, workspaceId: activeWorkspace.id });
      }
    },
    [user, activeWorkspace.id],
  );

  const saveAutomationRecord = useCallback(
    async (item: AutomationScriptRecord) => {
      setAutomations((prev) => {
        const next = [item, ...prev.filter((a) => a.id !== item.id)];
        saveLocalAutomations(next);
        return next;
      });
      if (user && user.emailVerified && firebaseConfigured) {
        await saveAutomationCloud(item, user.uid, activeWorkspace.id);
      }
    },
    [user, activeWorkspace.id],
  );

  const incrementAiUsage = useCallback(() => {
    setAiRequestsSession((c) => c + 1);
  }, []);

  const saveStepSession = useCallback(
    async (session: StepExecutionSessionRecord, recordCloudRun = false) => {
      const updatedList = saveStepSessionRecord(session);
      setStepSessions(updatedList);
      if (recordCloudRun) {
        const completedCount = session.records.filter((r) => r.status === 'completed').length;
        const failedCount = session.records.filter((r) => r.status === 'failed').length;
        await recordExecutionRun({
          id: session.id,
          ownerId: user?.uid || 'local_user',
          workspaceId: activeWorkspace.id,
          mode: 'batch-solve',
          status: session.status === 'completed' ? 'completed' : session.status === 'paused' ? 'paused' : 'stopped',
          totalQuestions: Math.max(1, session.records.length),
          completedQuestions: completedCount,
          failedQuestions: failedCount,
          currentIndex: session.currentIndex,
          batchSize: 1,
          durationMs: session.elapsedMs,
          createdAt: session.startedAt,
          updatedAt: session.updatedAt,
        });
      }
    },
    [recordExecutionRun, user?.uid, activeWorkspace.id],
  );

  const removeStepSession = useCallback((sessionId: string) => {
    setStepSessions(deleteStepSessionRecord(sessionId));
  }, []);

  const openStepSessionReplay = useCallback((session: StepExecutionSessionRecord) => {
    setReplaySessionRequest(session);
    setActivePage('assistant');
  }, []);

  const clearReplaySessionRequest = useCallback(() => {
    setReplaySessionRequest(null);
  }, []);

  useEffect(() => {
    if (typeof window === 'undefined') return;
    const currentPath = window.location.pathname;
    if (activePage === 'live-solver' && currentPath !== '/live-solver') {
      window.history.replaceState(null, '', '/live-solver');
    } else if (activePage !== 'live-solver' && currentPath === '/live-solver') {
      window.history.replaceState(null, '', '/');
    }
  }, [activePage]);

  const isAdmin = Boolean(
    userProfile?.role === 'admin' ||
      (user?.emailVerified && user?.email?.toLowerCase() === 'mbogokiiru@gmail.com'),
  );

  const currentPlan: SubscriptionPlanId = userProfile?.plan || activeWorkspace.plan || 'free';

  return (
    <AppContext.Provider
      value={{
        activePage,
        setActivePage,
        theme,
        toggleTheme,
        globalSearch,
        setGlobalSearch,
        user,
        authReady,
        userProfile,
        isAdmin,
        cloudStatus,
        signInWithGoogle,
        signInWithEmail,
        registerWithEmail,
        sendPasswordReset,
        logout,
        workspaces,
        activeWorkspace,
        switchWorkspace,
        createWorkspace,
        workbooks,
        activeWorkbook,
        setActiveWorkbook,
        openWorkbookById,
        saveCurrentWorkbook,
        createNewWorkbook,
        duplicateWorkbook,
        deleteWorkbook,
        undoWorkbook,
        redoWorkbook,
        canUndo: undoStack.length > 0,
        canRedo: redoStack.length > 0,
        isSaving,
        aiProvider,
        setAiProvider,
        aiModel,
        setAiModel,
        serverHealth,
        aiRequestsSession,
        incrementAiUsage,
        currentPlan,
        executionRuns,
        recordExecutionRun,
        automations,
        saveAutomationRecord,
        notifications,
        addNotification,
        markAllNotificationsRead,
        formulaLabPrefill,
        setFormulaLabPrefill,
        stepSessions,
        saveStepSession,
        removeStepSession,
        replaySessionRequest,
        openStepSessionReplay,
        clearReplaySessionRequest,
        assistantPrefillQuestion,
        setAssistantPrefillQuestion,
      }}
    >
      {children}
    </AppContext.Provider>
  );
};

export function useApp(): AppContextValue {
  const ctx = useContext(AppContext);
  if (!ctx) throw new Error('useApp must be used within AppProvider');
  return ctx;
}
