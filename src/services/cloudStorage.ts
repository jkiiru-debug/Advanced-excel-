import {
  collection,
  deleteDoc,
  doc,
  getDoc,
  getDocs,
  orderBy,
  query,
  serverTimestamp,
  setDoc,
  updateDoc,
  where,
  limit,
} from 'firebase/firestore';
import type { User } from 'firebase/auth';
import {
  clampString,
  db,
  firebaseConfigured,
  handleFirestoreError,
  OperationType,
  sanitizeId,
} from '../firebase';
import type {
  AutomationScriptRecord,
  ExecutionRunRecord,
  SheetData,
  UserProfileRecord,
  WorkbookModel,
  WorkbookVersionSnapshot,
  WorkspaceInvitationRecord,
  WorkspaceMemberRecord,
  WorkspaceRecord,
} from '../types/excel';
import { createEmptySheet, sanitizeWorkbookModel } from '../utils/workbook';

const LOCAL_WORKBOOKS_KEY = 'sheetcraft_local_workbooks_v2';
const LOCAL_RUNS_KEY = 'sheetcraft_local_runs_v2';
const LOCAL_AUTOMATIONS_KEY = 'sheetcraft_local_automations_v2';

export function saveLocalWorkbooks(workbooks: WorkbookModel[]): void {
  try {
    localStorage.setItem(LOCAL_WORKBOOKS_KEY, JSON.stringify(workbooks.slice(0, 30)));
  } catch {
    // ignore
  }
}

export function loadLocalWorkbooks(): WorkbookModel[] {
  try {
    const raw = localStorage.getItem(LOCAL_WORKBOOKS_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    return parsed
      .map((item) => sanitizeWorkbookModel(item))
      .filter((wb): wb is WorkbookModel => wb !== null);
  } catch {
    return [];
  }
}

export function saveLocalRuns(runs: ExecutionRunRecord[]): void {
  try {
    localStorage.setItem(LOCAL_RUNS_KEY, JSON.stringify(runs.slice(0, 50)));
  } catch {
    // ignore
  }
}

export function loadLocalRuns(): ExecutionRunRecord[] {
  try {
    const raw = localStorage.getItem(LOCAL_RUNS_KEY);
    return raw ? (JSON.parse(raw) as ExecutionRunRecord[]) : [];
  } catch {
    return [];
  }
}

export function saveLocalAutomations(items: AutomationScriptRecord[]): void {
  try {
    localStorage.setItem(LOCAL_AUTOMATIONS_KEY, JSON.stringify(items.slice(0, 40)));
  } catch {
    // ignore
  }
}

export function loadLocalAutomations(): AutomationScriptRecord[] {
  try {
    const raw = localStorage.getItem(LOCAL_AUTOMATIONS_KEY);
    return raw ? (JSON.parse(raw) as AutomationScriptRecord[]) : [];
  } catch {
    return [];
  }
}

function toIsoString(val: unknown): string {
  if (typeof val === 'string') return val;
  if (val && typeof val === 'object' && 'toDate' in val && typeof (val as { toDate: () => Date }).toDate === 'function') {
    return (val as { toDate: () => Date }).toDate().toISOString();
  }
  return new Date().toISOString();
}

// Convert 2D sheet rows to Firestore-safe array of row maps (Firestore forbids nested arrays directly!)
function serializeRowsForFirestore(rows: SheetData['rows']): Array<{ cells: (string | number | boolean | null)[] }> {
  return rows.slice(0, 1500).map((r) => ({
    cells: r.slice(0, 100).map((c) => (c === undefined ? null : c)),
  }));
}

function deserializeRowsFromFirestore(rawRows: unknown): SheetData['rows'] {
  if (!Array.isArray(rawRows)) return [[]];
  return rawRows.map((entry) => {
    if (Array.isArray(entry)) return entry;
    if (entry && typeof entry === 'object' && 'cells' in entry && Array.isArray((entry as { cells: unknown[] }).cells)) {
      return (entry as { cells: (string | number | boolean | null)[] }).cells;
    }
    return [];
  });
}

export async function bootstrapUserAndPersonalWorkspace(
  user: User,
  preferredTheme: 'light' | 'dark',
): Promise<{ profile: UserProfileRecord; workspaces: WorkspaceRecord[] }> {
  if (!db || !firebaseConfigured || !user.emailVerified) {
    const now = new Date().toISOString();
    return {
      profile: {
        uid: user.uid,
        displayName: user.displayName || user.email?.split('@')[0] || 'Workspace User',
        email: user.email || undefined,
        role: 'user',
        plan: 'free',
        activeWorkspaceId: 'ws_personal',
        theme: preferredTheme,
        aiRequestsUsed: 0,
        storageBytesUsed: 0,
        createdAt: now,
        updatedAt: now,
      },
      workspaces: [
        {
          id: 'ws_personal',
          name: 'Personal Workspace',
          type: 'personal',
          ownerId: user.uid,
          plan: 'free',
          createdAt: now,
          updatedAt: now,
        },
      ],
    };
  }

  const uid = sanitizeId(user.uid);
  const userPath = `users/${uid}`;
  const personalWsId = sanitizeId(`ws_${uid}_personal`);
  const isBootstrapAdmin = Boolean(user.emailVerified && user.email?.toLowerCase() === 'mbogokiiru@gmail.com');

  let profile: UserProfileRecord | null = null;
  try {
    const snap = await getDoc(doc(db, 'users', uid));
    if (snap.exists()) {
      const d = snap.data();
      profile = {
        uid: d.uid,
        displayName: d.displayName,
        email: user.email || undefined,
        role: d.role,
        plan: d.plan,
        activeWorkspaceId: d.activeWorkspaceId || personalWsId,
        theme: d.theme || preferredTheme,
        aiRequestsUsed: Number(d.aiRequestsUsed || 0),
        storageBytesUsed: Number(d.storageBytesUsed || 0),
        createdAt: toIsoString(d.createdAt),
        updatedAt: toIsoString(d.updatedAt),
      };
    }
  } catch (err) {
    handleFirestoreError(err, OperationType.GET, userPath);
  }

  // Ensure personal workspace exists first
  try {
    const wsSnap = await getDoc(doc(db, 'workspaces', personalWsId));
    if (!wsSnap.exists()) {
      await setDoc(doc(db, 'workspaces', personalWsId), {
        id: personalWsId,
        name: clampString(`${user.displayName || 'My'} Workspace`, 120, 'Personal Workspace'),
        type: 'personal',
        ownerId: uid,
        plan: 'free',
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
      await setDoc(doc(db, 'workspaces', personalWsId, 'members', uid), {
        uid,
        displayName: clampString(user.displayName || user.email || 'Owner', 120, 'Owner'),
        role: 'owner',
        addedBy: uid,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    }
  } catch (err) {
    handleFirestoreError(err, OperationType.WRITE, `workspaces/${personalWsId}`);
  }

  if (!profile) {
    try {
      const newProfilePayload = {
        uid,
        displayName: clampString(user.displayName || user.email?.split('@')[0] || 'User', 120, 'User'),
        role: isBootstrapAdmin ? 'admin' : 'user',
        plan: 'free',
        activeWorkspaceId: personalWsId,
        theme: preferredTheme,
        aiRequestsUsed: 0,
        storageBytesUsed: 0,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      };
      await setDoc(doc(db, 'users', uid), newProfilePayload);
      if (user.email) {
        await setDoc(doc(db, 'users', uid, 'private', 'info'), {
          uid,
          email: clampString(user.email, 320),
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
      }
      const now = new Date().toISOString();
      profile = {
        uid,
        displayName: newProfilePayload.displayName,
        email: user.email || undefined,
        role: newProfilePayload.role as 'user' | 'admin',
        plan: 'free',
        activeWorkspaceId: personalWsId,
        theme: preferredTheme,
        aiRequestsUsed: 0,
        storageBytesUsed: 0,
        createdAt: now,
        updatedAt: now,
      };
    } catch (err) {
      handleFirestoreError(err, OperationType.CREATE, userPath);
    }
  }

  // Load owned workspaces
  const workspaces: WorkspaceRecord[] = [];
  try {
    const wsQuery = query(collection(db, 'workspaces'), where('ownerId', '==', uid));
    const wsSnaps = await getDocs(wsQuery);
    wsSnaps.forEach((docSnap) => {
      const d = docSnap.data();
      workspaces.push({
        id: d.id,
        name: d.name,
        type: d.type,
        ownerId: d.ownerId,
        plan: d.plan,
        createdAt: toIsoString(d.createdAt),
        updatedAt: toIsoString(d.updatedAt),
      });
    });
  } catch (err) {
    handleFirestoreError(err, OperationType.LIST, 'workspaces');
  }

  return { profile, workspaces };
}

export async function saveWorkbookCloud(
  workbook: WorkbookModel,
  uid: string,
  versionSummary = 'Saved workbook changes',
): Promise<WorkbookModel> {
  if (!db || !firebaseConfigured) return workbook;

  const wbId = sanitizeId(workbook.id);
  const wsId = sanitizeId(workbook.workspaceId || `ws_${uid}_personal`);
  const wbRef = doc(db, 'workbooks', wbId);

  try {
    const existingSnap = await getDoc(wbRef);
    const nextVersion = existingSnap.exists() ? Number(existingSnap.data().versionCount || 1) + 1 : 1;

    const safeSheets = workbook.sheets.length > 0 ? workbook.sheets.slice(0, 50) : [createEmptySheet('Sheet1')];
    const safeSheetOrder = safeSheets.map((s) => clampString(s.name, 100, 'Sheet1'));
    const sheetOrder = safeSheetOrder.length > 0 ? safeSheetOrder : ['Sheet1'];
    const safeEditors = workbook.editorIds.slice(0, 25).map((id) => sanitizeId(id)).filter(Boolean);
    const safeViewers = workbook.viewerIds.slice(0, 25).map((id) => sanitizeId(id)).filter(Boolean);

    if (!existingSnap.exists()) {
      await setDoc(wbRef, {
        id: wbId,
        ownerId: sanitizeId(uid),
        workspaceId: wsId,
        name: clampString(workbook.name, 160, 'Untitled Workbook'),
        folder: clampString(workbook.folder, 100, 'General'),
        description: clampString(workbook.description, 1000, ''),
        activeSheet: clampString(workbook.activeSheet || sheetOrder[0], 100, 'Sheet1'),
        sheetOrder,
        editorIds: safeEditors,
        viewerIds: safeViewers,
        versionCount: 1,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    } else {
      const existingData = existingSnap.data();
      const isOwner = existingData.ownerId === sanitizeId(uid);
      if (isOwner) {
        await updateDoc(wbRef, {
          name: clampString(workbook.name, 160, 'Untitled Workbook'),
          folder: clampString(workbook.folder, 100, 'General'),
          description: clampString(workbook.description, 1000, ''),
          activeSheet: clampString(workbook.activeSheet || sheetOrder[0], 100, 'Sheet1'),
          sheetOrder,
          editorIds: safeEditors,
          viewerIds: safeViewers,
          versionCount: nextVersion,
          updatedAt: serverTimestamp(),
        });
      } else {
        // Collaborator editors are restricted by Firestore Rules to worksheet layout/version updates
        await updateDoc(wbRef, {
          activeSheet: clampString(workbook.activeSheet || sheetOrder[0], 100, 'Sheet1'),
          sheetOrder,
          versionCount: nextVersion,
          updatedAt: serverTimestamp(),
        });
      }
    }

    // Save sheets subcollection
    for (const sheet of workbook.sheets.slice(0, 50)) {
      const sheetId = sanitizeId(sheet.id || sheet.name);
      await setDoc(doc(db, 'workbooks', wbId, 'sheets', sheetId), {
        id: sheetId,
        workbookId: wbId,
        name: clampString(sheet.name, 100, 'Sheet1'),
        rowCount: Math.min(sheet.rows.length, 5000),
        colCount: Math.min(Math.max(...sheet.rows.map((r) => r.length), 1), 100),
        rows: serializeRowsForFirestore(sheet.rows),
        colWidths: sheet.colWidths || {},
        cellStyles: sheet.cellStyles || {},
        frozenRows: Math.min(Math.max(sheet.frozenRows || 0, 0), 20),
        frozenCols: Math.min(Math.max(sheet.frozenCols || 0, 0), 20),
        updatedAt: serverTimestamp(),
      });
    }

    // Append immutable version snapshot (compact up to 200 rows per sheet for snapshot)
    const verId = sanitizeId(`ver_${nextVersion}_${Date.now()}`);
    await setDoc(doc(db, 'workbooks', wbId, 'versions', verId), {
      id: verId,
      workbookId: wbId,
      versionNumber: nextVersion,
      summary: clampString(versionSummary, 300, 'Workbook snapshot'),
      createdBy: uid,
      sheets: workbook.sheets.slice(0, 20).map((s) => ({
        id: sanitizeId(s.id || s.name),
        name: clampString(s.name, 100, 'Sheet1'),
        rows: serializeRowsForFirestore(s.rows.slice(0, 200)),
      })),
      createdAt: serverTimestamp(),
    });

    await recordAuditLogCloud(uid, wsId, 'WORKBOOK_SAVE', 'workbook', wbId, `Saved "${workbook.name}" (v${nextVersion})`);

    return {
      ...workbook,
      id: wbId,
      workspaceId: wsId,
      ownerId: existingSnap.exists() ? existingSnap.data().ownerId : uid,
      versionCount: nextVersion,
      updatedAt: new Date().toISOString(),
    };
  } catch (err) {
    handleFirestoreError(err, OperationType.WRITE, `workbooks/${wbId}`);
  }
}

export async function listUserWorkbooksCloud(uid: string): Promise<WorkbookModel[]> {
  if (!db || !firebaseConfigured) return [];
  const safeUid = sanitizeId(uid);

  try {
    const [ownedSnap, editorSnap, viewerSnap] = await Promise.all([
      getDocs(query(collection(db, 'workbooks'), where('ownerId', '==', safeUid), limit(50))),
      getDocs(query(collection(db, 'workbooks'), where('editorIds', 'array-contains', safeUid), limit(25))),
      getDocs(query(collection(db, 'workbooks'), where('viewerIds', 'array-contains', safeUid), limit(25))),
    ]);

    const seenDocs = new Map<string, typeof ownedSnap.docs[number]>();
    for (const snap of [ownedSnap, editorSnap, viewerSnap]) {
      for (const wbDoc of snap.docs) {
        if (!seenDocs.has(wbDoc.id)) {
          seenDocs.set(wbDoc.id, wbDoc);
        }
      }
    }

    const results: WorkbookModel[] = [];

    for (const wbDoc of seenDocs.values()) {
      const d = wbDoc.data();
      const sheetsSnap = await getDocs(collection(db, 'workbooks', wbDoc.id, 'sheets'));
      const sheets: SheetData[] = sheetsSnap.docs.map((sDoc) => {
        const sd = sDoc.data();
        return {
          id: sd.id,
          name: sd.name,
          rows: deserializeRowsFromFirestore(sd.rows),
          colWidths: sd.colWidths || {},
          rowHeights: {},
          cellStyles: sd.cellStyles || {},
          frozenRows: sd.frozenRows || 0,
          frozenCols: sd.frozenCols || 0,
        };
      });

      const safeSheets = sheets.length > 0 ? sheets : [createEmptySheet(d.activeSheet || 'Sheet1')];
      const normalizedWb = sanitizeWorkbookModel({
        id: d.id,
        name: d.name,
        folder: d.folder,
        description: d.description || '',
        workspaceId: d.workspaceId,
        ownerId: d.ownerId,
        activeSheet: d.activeSheet || safeSheets[0].name,
        sheets: safeSheets,
        editorIds: d.editorIds || [],
        viewerIds: d.viewerIds || [],
        versionCount: Number(d.versionCount || 1),
        createdAt: toIsoString(d.createdAt),
        updatedAt: toIsoString(d.updatedAt),
      });
      if (normalizedWb) {
        results.push(normalizedWb);
      }
    }
    return results;
  } catch (err) {
    handleFirestoreError(err, OperationType.LIST, 'workbooks');
  }
}

export async function deleteWorkbookCloud(workbookId: string): Promise<void> {
  if (!db || !firebaseConfigured) return;
  const wbId = sanitizeId(workbookId);
  try {
    const wbRef = doc(db, 'workbooks', wbId);
    const snap = await getDoc(wbRef);
    if (!snap.exists()) return;
    await deleteDoc(wbRef);
  } catch (err) {
    handleFirestoreError(err, OperationType.DELETE, `workbooks/${wbId}`);
  }
}

export async function listWorkbookVersionsCloud(workbookId: string): Promise<WorkbookVersionSnapshot[]> {
  if (!db || !firebaseConfigured) return [];
  const wbId = sanitizeId(workbookId);
  try {
    const q = query(collection(db, 'workbooks', wbId, 'versions'), orderBy('versionNumber', 'desc'), limit(20));
    const snaps = await getDocs(q);
    return snaps.docs.map((dSnap) => {
      const d = dSnap.data();
      return {
        id: d.id,
        workbookId: d.workbookId,
        versionNumber: Number(d.versionNumber),
        summary: d.summary,
        createdBy: d.createdBy,
        sheets: (Array.isArray(d.sheets) ? d.sheets : []).map((s: { id: string; name: string; rows: unknown }) => ({
          id: s.id,
          name: s.name,
          rows: deserializeRowsFromFirestore(s.rows),
        })),
        createdAt: toIsoString(d.createdAt),
      };
    });
  } catch (err) {
    handleFirestoreError(err, OperationType.LIST, `workbooks/${wbId}/versions`);
  }
}

export async function saveExecutionRunCloud(run: ExecutionRunRecord): Promise<void> {
  if (!db || !firebaseConfigured) return;
  const runId = sanitizeId(run.id);
  const ownerId = sanitizeId(run.ownerId);
  const workspaceId = sanitizeId(run.workspaceId);
  try {
    const ref = doc(db, 'executionRuns', runId);
    const snap = await getDoc(ref);
    if (!snap.exists()) {
      await setDoc(ref, {
        id: runId,
        ownerId,
        workspaceId,
        mode: run.mode,
        status: run.status,
        totalQuestions: Math.max(1, Math.min(100000, Math.trunc(run.totalQuestions))),
        completedQuestions: Math.max(0, Math.min(100000, Math.trunc(run.completedQuestions))),
        failedQuestions: Math.max(0, Math.min(100000, Math.trunc(run.failedQuestions))),
        currentIndex: Math.max(0, Math.min(100000, Math.trunc(run.currentIndex))),
        batchSize: Math.max(1, Math.min(1000, Math.trunc(run.batchSize))),
        durationMs: Math.max(0, Math.min(864000000, Math.trunc(run.durationMs))),
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    } else {
      const existingStatus = snap.data().status;
      if (existingStatus !== 'running' && existingStatus !== 'paused') {
        return;
      }
      await updateDoc(ref, {
        status: run.status,
        completedQuestions: Math.max(0, Math.min(100000, Math.trunc(run.completedQuestions))),
        failedQuestions: Math.max(0, Math.min(100000, Math.trunc(run.failedQuestions))),
        currentIndex: Math.max(0, Math.min(100000, Math.trunc(run.currentIndex))),
        batchSize: Math.max(1, Math.min(1000, Math.trunc(run.batchSize))),
        durationMs: Math.max(0, Math.min(864000000, Math.trunc(run.durationMs))),
        updatedAt: serverTimestamp(),
      });
    }
  } catch (err) {
    handleFirestoreError(err, OperationType.WRITE, `executionRuns/${runId}`);
  }
}

export async function listExecutionRunsCloud(uid: string): Promise<ExecutionRunRecord[]> {
  if (!db || !firebaseConfigured) return [];
  try {
    const q = query(collection(db, 'executionRuns'), where('ownerId', '==', uid), limit(30));
    const snaps = await getDocs(q);
    return snaps.docs.map((dSnap) => {
      const d = dSnap.data();
      return {
        id: d.id,
        ownerId: d.ownerId,
        workspaceId: d.workspaceId,
        mode: d.mode,
        status: d.status,
        totalQuestions: Number(d.totalQuestions),
        completedQuestions: Number(d.completedQuestions),
        failedQuestions: Number(d.failedQuestions),
        currentIndex: Number(d.currentIndex),
        batchSize: Number(d.batchSize),
        durationMs: Number(d.durationMs),
        createdAt: toIsoString(d.createdAt),
        updatedAt: toIsoString(d.updatedAt),
      };
    });
  } catch (err) {
    handleFirestoreError(err, OperationType.LIST, 'executionRuns');
  }
}

export async function saveAutomationCloud(
  item: AutomationScriptRecord,
  uid: string,
  workspaceId: string,
): Promise<void> {
  if (!db || !firebaseConfigured) return;
  const autoId = sanitizeId(item.id);
  const autoRef = doc(db, 'automations', autoId);
  try {
    const existingSnap = await getDoc(autoRef);
    if (!existingSnap.exists()) {
      await setDoc(autoRef, {
        id: autoId,
        ownerId: sanitizeId(uid),
        workspaceId: sanitizeId(workspaceId),
        name: clampString(item.name, 160, 'Automation Script'),
        targetPlatform: item.targetPlatform,
        description: clampString(item.description, 1000, ''),
        scriptCode: clampString(item.scriptCode, 50000, '// empty'),
        isReviewed: Boolean(item.isReviewed),
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    } else {
      await updateDoc(autoRef, {
        name: clampString(item.name, 160, 'Automation Script'),
        targetPlatform: item.targetPlatform,
        description: clampString(item.description, 1000, ''),
        scriptCode: clampString(item.scriptCode, 50000, '// empty'),
        isReviewed: Boolean(item.isReviewed),
        updatedAt: serverTimestamp(),
      });
    }
  } catch (err) {
    handleFirestoreError(err, OperationType.WRITE, `automations/${autoId}`);
  }
}

export async function createWorkspaceCloud(
  uid: string,
  displayName: string,
  name: string,
  type: 'personal' | 'organization',
): Promise<WorkspaceRecord> {
  const wsId = sanitizeId(`ws_${Date.now()}`);
  const now = new Date().toISOString();
  const ws: WorkspaceRecord = {
    id: wsId,
    name: clampString(name, 120, 'Team Workspace'),
    type,
    ownerId: uid,
    plan: 'free',
    createdAt: now,
    updatedAt: now,
  };

  if (!db || !firebaseConfigured) return ws;

  try {
    await setDoc(doc(db, 'workspaces', wsId), {
      ...ws,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    });
    await setDoc(doc(db, 'workspaces', wsId, 'members', uid), {
      uid,
      displayName: clampString(displayName, 120, 'Owner'),
      role: 'owner',
      addedBy: uid,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    });
    return ws;
  } catch (err) {
    handleFirestoreError(err, OperationType.CREATE, `workspaces/${wsId}`);
  }
}

export async function listWorkspaceMembersAndInvitesCloud(workspaceId: string): Promise<{
  members: WorkspaceMemberRecord[];
  invitations: WorkspaceInvitationRecord[];
}> {
  if (!db || !firebaseConfigured) return { members: [], invitations: [] };
  const wsId = sanitizeId(workspaceId);
  try {
    const membersSnap = await getDocs(collection(db, 'workspaces', wsId, 'members'));
    const members: WorkspaceMemberRecord[] = membersSnap.docs.map((dSnap) => {
      const d = dSnap.data();
      return {
        uid: d.uid,
        displayName: d.displayName,
        role: d.role,
        addedBy: d.addedBy,
        createdAt: toIsoString(d.createdAt),
        updatedAt: toIsoString(d.updatedAt),
      };
    });

    const invitesSnap = await getDocs(collection(db, 'workspaces', wsId, 'invitations'));
    const invitations: WorkspaceInvitationRecord[] = invitesSnap.docs.map((dSnap) => {
      const d = dSnap.data();
      return {
        id: d.id,
        workspaceId: d.workspaceId,
        inviteeEmail: d.inviteeEmail,
        role: d.role,
        status: d.status,
        invitedBy: d.invitedBy,
        createdAt: toIsoString(d.createdAt),
        updatedAt: toIsoString(d.updatedAt),
      };
    });

    return { members, invitations };
  } catch (err) {
    handleFirestoreError(err, OperationType.LIST, `workspaces/${wsId}/members`);
  }
}

export async function inviteWorkspaceMemberCloud(
  workspaceId: string,
  inviteeEmail: string,
  role: 'editor' | 'viewer',
  invitedBy: string,
): Promise<WorkspaceInvitationRecord> {
  const wsId = sanitizeId(workspaceId);
  const invId = sanitizeId(`inv_${Date.now()}`);
  const now = new Date().toISOString();
  const inv: WorkspaceInvitationRecord = {
    id: invId,
    workspaceId: wsId,
    inviteeEmail: clampString(inviteeEmail, 320),
    role,
    status: 'pending',
    invitedBy,
    createdAt: now,
    updatedAt: now,
  };

  if (!db || !firebaseConfigured) return inv;

  try {
    await setDoc(doc(db, 'workspaces', wsId, 'invitations', invId), {
      ...inv,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    });
    return inv;
  } catch (err) {
    handleFirestoreError(err, OperationType.CREATE, `workspaces/${wsId}/invitations/${invId}`);
  }
}

export async function revokeWorkspaceInvitationCloud(workspaceId: string, inviteId: string): Promise<void> {
  if (!db || !firebaseConfigured) return;
  const wsId = sanitizeId(workspaceId);
  const invId = sanitizeId(inviteId);
  try {
    await updateDoc(doc(db, 'workspaces', wsId, 'invitations', invId), {
      status: 'revoked',
      updatedAt: serverTimestamp(),
    });
  } catch (err) {
    handleFirestoreError(err, OperationType.UPDATE, `workspaces/${wsId}/invitations/${invId}`);
  }
}

export async function recordAuditLogCloud(
  actorId: string,
  workspaceId: string,
  action: string,
  resourceType: string,
  resourceId: string,
  summary: string,
): Promise<void> {
  if (!db || !firebaseConfigured) return;
  const logId = sanitizeId(`audit_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`);
  try {
    await setDoc(doc(db, 'auditLogs', logId), {
      id: logId,
      actorId: sanitizeId(actorId),
      workspaceId: sanitizeId(workspaceId),
      action: clampString(action, 100),
      resourceType: clampString(resourceType, 64),
      resourceId: sanitizeId(resourceId),
      summary: clampString(summary, 400),
      createdAt: serverTimestamp(),
    });
  } catch {
    // Non-blocking audit log write
  }
}

export async function updateUserThemeCloud(uid: string, theme: 'light' | 'dark'): Promise<void> {
  if (!db || !firebaseConfigured) return;
  try {
    await updateDoc(doc(db, 'users', sanitizeId(uid)), {
      theme,
      updatedAt: serverTimestamp(),
    });
  } catch {
    // Non-blocking preference sync
  }
}
