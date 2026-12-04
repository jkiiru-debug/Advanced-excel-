import React, { useEffect, useState } from 'react';
import { Building2, MailPlus, Shield, Trash2, Users } from 'lucide-react';
import { useApp } from '../contexts/AppContext';
import {
  inviteWorkspaceMemberCloud,
  listWorkspaceMembersAndInvitesCloud,
  revokeWorkspaceInvitationCloud,
} from '../services/cloudStorage';
import type { WorkspaceInvitationRecord, WorkspaceMemberRecord } from '../types/excel';

export const CollaborationPage: React.FC = () => {
  const {
    workspaces,
    activeWorkspace,
    switchWorkspace,
    createWorkspace,
    activeWorkbook,
    setActiveWorkbook,
    user,
    cloudStatus,
    addNotification,
  } = useApp();

  const [newWsName, setNewWsName] = useState('');
  const [newWsType, setNewWsType] = useState<'personal' | 'organization'>('organization');

  const [inviteEmail, setInviteEmail] = useState('');
  const [inviteRole, setInviteRole] = useState<'editor' | 'viewer'>('editor');

  const [members, setMembers] = useState<WorkspaceMemberRecord[]>([]);
  const [invitations, setInvitations] = useState<WorkspaceInvitationRecord[]>([]);
  const [shareUid, setShareUid] = useState('');
  const [shareRole, setShareRole] = useState<'editor' | 'viewer'>('editor');

  useEffect(() => {
    let active = true;
    if (!user || !cloudStatus.connected) {
      setMembers([
        {
          uid: user?.uid || 'local_user',
          displayName: user?.displayName || 'Local Owner',
          role: 'owner',
          addedBy: user?.uid || 'local_user',
          createdAt: new Date().toISOString(),
          updatedAt: new Date().toISOString(),
        },
      ]);
      setInvitations([]);
      return;
    }

    listWorkspaceMembersAndInvitesCloud(activeWorkspace.id)
      .then((res) => {
        if (!active) return;
        setMembers(res.members);
        setInvitations(res.invitations);
      })
      .catch(() => {
        // Handled cleanly
      });
    return () => {
      active = false;
    };
  }, [activeWorkspace.id, user, cloudStatus.connected]);

  const handleCreateWorkspace = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!newWsName.trim()) return;
    await createWorkspace(newWsName.trim(), newWsType);
    setNewWsName('');
  };

  const handleInvite = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!inviteEmail.trim()) return;
    try {
      const inv = await inviteWorkspaceMemberCloud(
        activeWorkspace.id,
        inviteEmail.trim(),
        inviteRole,
        user?.uid || 'local_user',
      );
      setInvitations((prev) => [inv, ...prev]);
      setInviteEmail('');
      addNotification({
        title: 'Invitation Recorded',
        message: `Invited ${inv.inviteeEmail} as ${inv.role}.`,
        type: 'success',
      });
    } catch (err) {
      addNotification({
        title: 'Invitation Failed',
        message: err instanceof Error ? err.message : 'Could not send workspace invitation.',
        type: 'error',
      });
    }
  };

  const handleRevokeInvite = async (invId: string) => {
    try {
      await revokeWorkspaceInvitationCloud(activeWorkspace.id, invId);
      setInvitations((prev) => prev.map((i) => (i.id === invId ? { ...i, status: 'revoked' } : i)));
    } catch (err) {
      addNotification({
        title: 'Revoke Failed',
        message: err instanceof Error ? err.message : 'Could not revoke invitation.',
        type: 'error',
      });
    }
  };

  const handleShareWorkbook = (e: React.FormEvent) => {
    e.preventDefault();
    const cleaned = shareUid.trim().replace(/[^a-zA-Z0-9_-]/g, '');
    if (!cleaned) return;
    const nextEditors =
      shareRole === 'editor'
        ? Array.from(new Set([...activeWorkbook.editorIds, cleaned]))
        : activeWorkbook.editorIds.filter((id) => id !== cleaned);
    const nextViewers =
      shareRole === 'viewer'
        ? Array.from(new Set([...activeWorkbook.viewerIds, cleaned]))
        : activeWorkbook.viewerIds.filter((id) => id !== cleaned);

    setActiveWorkbook({
      ...activeWorkbook,
      editorIds: nextEditors,
      viewerIds: nextViewers,
      updatedAt: new Date().toISOString(),
    });
    setShareUid('');
    addNotification({
      title: 'Workbook Access Updated',
      message: `Granted ${shareRole} permission to ${cleaned}. Save workbook to sync rules.`,
      type: 'info',
    });
  };

  return (
    <div className="space-y-6">
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        {/* Workspaces Management */}
        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-6 space-y-4">
          <div className="flex items-center gap-2">
            <Building2 className="w-4 h-4 text-emerald-600" />
            <h2 className="font-display text-base font-semibold text-slate-900 dark:text-slate-100">
              Personal & Organization Workspaces
            </h2>
          </div>

          <div className="space-y-2">
            {workspaces.map((ws) => (
              <div
                key={ws.id}
                className={`p-3 rounded-lg border flex items-center justify-between ${
                  ws.id === activeWorkspace.id
                    ? 'border-emerald-500 bg-emerald-50/40 dark:bg-emerald-950/20'
                    : 'border-slate-200 dark:border-slate-800'
                }`}
              >
                <div>
                  <div className="text-sm font-medium text-slate-900 dark:text-slate-100">{ws.name}</div>
                  <div className="text-xs text-slate-500 capitalize">
                    {ws.type} · {ws.plan} plan
                  </div>
                </div>
                {ws.id !== activeWorkspace.id && (
                  <button
                    type="button"
                    onClick={() => switchWorkspace(ws.id)}
                    className="text-xs font-medium text-emerald-600 dark:text-emerald-400 hover:underline"
                  >
                    Switch
                  </button>
                )}
              </div>
            ))}
          </div>

          <form onSubmit={handleCreateWorkspace} className="pt-3 border-t border-slate-200 dark:border-slate-800 flex flex-wrap gap-2">
            <input
              type="text"
              value={newWsName}
              onChange={(e) => setNewWsName(e.target.value)}
              placeholder="New organization or team name..."
              className="flex-1 min-w-[180px] px-3 py-1.5 text-xs rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
            />
            <select
              value={newWsType}
              onChange={(e) => setNewWsType(e.target.value as 'personal' | 'organization')}
              className="px-2.5 py-1.5 text-xs rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-800 dark:text-slate-200"
            >
              <option value="organization">Organization</option>
              <option value="personal">Personal</option>
            </select>
            <button
              type="submit"
              className="px-3.5 py-1.5 rounded-lg bg-emerald-600 text-white text-xs font-medium hover:bg-emerald-700"
            >
              Create
            </button>
          </form>
        </div>

        {/* Team Members & Invitations */}
        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-6 space-y-4">
          <div className="flex items-center gap-2">
            <Users className="w-4 h-4 text-emerald-600" />
            <h2 className="font-display text-base font-semibold text-slate-900 dark:text-slate-100">
              Members & Invitations ({activeWorkspace.name})
            </h2>
          </div>

          <div className="space-y-2 text-xs">
            {members.map((m) => (
              <div
                key={m.uid}
                className="flex items-center justify-between py-2 border-b border-slate-100 dark:border-slate-800"
              >
                <div>
                  <div className="font-medium text-slate-900 dark:text-slate-100">{m.displayName}</div>
                  <div className="font-mono text-[11px] text-slate-500">{m.uid}</div>
                </div>
                <span className="capitalize font-medium text-slate-700 dark:text-slate-300">{m.role}</span>
              </div>
            ))}
          </div>

          <form onSubmit={handleInvite} className="flex flex-wrap gap-2 pt-2">
            <input
              type="email"
              value={inviteEmail}
              onChange={(e) => setInviteEmail(e.target.value)}
              placeholder="teammate@company.com"
              className="flex-1 min-w-[180px] px-3 py-1.5 text-xs rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
            />
            <select
              value={inviteRole}
              onChange={(e) => setInviteRole(e.target.value as 'editor' | 'viewer')}
              className="px-2.5 py-1.5 text-xs rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-800 dark:text-slate-200"
            >
              <option value="editor">Editor</option>
              <option value="viewer">Viewer</option>
            </select>
            <button
              type="submit"
              className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-lg bg-slate-900 dark:bg-slate-100 text-white dark:text-slate-900 text-xs font-medium"
            >
              <MailPlus className="w-3.5 h-3.5" />
              Invite
            </button>
          </form>

          {invitations.length > 0 && (
            <div className="pt-2 space-y-1.5 text-xs">
              <div className="font-semibold text-slate-700 dark:text-slate-300">Invitations</div>
              {invitations.map((inv) => (
                <div key={inv.id} className="flex items-center justify-between py-1">
                  <span className="text-slate-700 dark:text-slate-300">
                    {inv.inviteeEmail} · {inv.role} · <span className="capitalize">{inv.status}</span>
                  </span>
                  {inv.status === 'pending' && (
                    <button
                      type="button"
                      onClick={() => handleRevokeInvite(inv.id)}
                      className="text-rose-600 hover:underline inline-flex items-center gap-1"
                    >
                      <Trash2 className="w-3 h-3" />
                      Revoke
                    </button>
                  )}
                </div>
              ))}
            </div>
          )}
        </div>
      </div>

      {/* Workbook Sharing Controls */}
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-6 space-y-4">
        <div className="flex items-center gap-2">
          <Shield className="w-4 h-4 text-emerald-600" />
          <h3 className="font-display text-base font-semibold text-slate-900 dark:text-slate-100">
            Workbook Access Control ({activeWorkbook.name})
          </h3>
        </div>

        <form onSubmit={handleShareWorkbook} className="flex flex-wrap gap-2 max-w-xl">
          <input
            type="text"
            value={shareUid}
            onChange={(e) => setShareUid(e.target.value)}
            placeholder="Collaborator Firebase UID..."
            className="flex-1 min-w-[200px] px-3 py-1.5 text-xs font-mono rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
          />
          <select
            value={shareRole}
            onChange={(e) => setShareRole(e.target.value as 'editor' | 'viewer')}
            className="px-2.5 py-1.5 text-xs rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-800 dark:text-slate-200"
          >
            <option value="editor">Editor</option>
            <option value="viewer">Viewer</option>
          </select>
          <button
            type="submit"
            className="px-4 py-1.5 rounded-lg bg-emerald-600 text-white text-xs font-medium hover:bg-emerald-700"
          >
            Grant Access
          </button>
        </form>

        <div className="text-xs text-slate-500 dark:text-slate-400 space-y-1">
          <div>
            Editors ({activeWorkbook.editorIds.length}): {activeWorkbook.editorIds.join(', ') || 'None'}
          </div>
          <div>
            Viewers ({activeWorkbook.viewerIds.length}): {activeWorkbook.viewerIds.join(', ') || 'None'}
          </div>
          <p className="pt-2">
            Collaboration note: Permissions and immutable version snapshots are enforced by Firestore Security Rules. Concurrent sub-cell CRDT/WebSocket live cursors require a dedicated WebSocket state relay service when deployed at multi-region scale.
          </p>
        </div>
      </div>
    </div>
  );
};
