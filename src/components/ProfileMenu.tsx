import { Check, ChevronDown, Copy, PencilLine, Plus, Trash2, X } from 'lucide-react';
import { useEffect, useRef, useState } from 'react';
import type { Profile, ProfileAction } from '../../shared/types';

interface ProfileMenuProps {
  profiles: Profile[];
  activeProfileId: string;
  onAction: (action: ProfileAction) => void;
}

export function ProfileMenu({ profiles, activeProfileId, onAction }: ProfileMenuProps) {
  const [open, setOpen] = useState(false);
  const [creating, setCreating] = useState(false);
  const [editingId, setEditingId] = useState<string | null>(null);
  const [confirmId, setConfirmId] = useState<string | null>(null);
  const [draft, setDraft] = useState('');
  const rootRef = useRef<HTMLDivElement>(null);
  const active = profiles.find((profile) => profile.id === activeProfileId) ?? profiles[0];

  useEffect(() => {
    if (!open) return;
    const onPointerDown = (event: MouseEvent) => {
      if (!rootRef.current?.contains(event.target as Node)) close();
    };
    document.addEventListener('mousedown', onPointerDown);
    return () => document.removeEventListener('mousedown', onPointerDown);
  }, [open]);

  function close() {
    setOpen(false);
    setCreating(false);
    setEditingId(null);
    setConfirmId(null);
    setDraft('');
  }

  function commitRename() {
    const name = draft.trim();
    if (editingId && name) onAction({ type: 'rename', id: editingId, name });
    setEditingId(null);
    setDraft('');
  }

  function commitCreate() {
    const name = draft.trim();
    onAction({ type: 'create', name: name || 'Nouveau profil' });
    setCreating(false);
    setDraft('');
  }

  return (
    <div className="profile-menu" ref={rootRef}>
      <button
        type="button"
        className={`profile-trigger ${open ? 'active' : ''}`}
        onClick={() => (open ? close() : setOpen(true))}
        aria-expanded={open}
      >
        <span className="profile-glyph" aria-hidden="true" />
        <span className="profile-name">{active?.name ?? 'Profil'}</span>
        <ChevronDown size={15} className="chevron" />
      </button>

      {open && (
        <div className="profile-popover">
          <p className="popover-title">Profils</p>
          <ul className="profile-list">
            {profiles.map((profile) => (
              <li key={profile.id} className={`profile-row ${profile.id === activeProfileId ? 'current' : ''}`}>
                {editingId === profile.id ? (
                  <input
                    className="profile-input"
                    value={draft}
                    autoFocus
                    maxLength={32}
                    onChange={(event) => setDraft(event.target.value)}
                    onKeyDown={(event) => {
                      if (event.key === 'Enter') commitRename();
                      if (event.key === 'Escape') {
                        setEditingId(null);
                        setDraft('');
                      }
                    }}
                    onBlur={commitRename}
                  />
                ) : (
                  <button
                    type="button"
                    className="profile-select"
                    onClick={() => {
                      onAction({ type: 'select', id: profile.id });
                      close();
                    }}
                  >
                    <span className="profile-check">
                      {profile.id === activeProfileId && <Check size={14} />}
                    </span>
                    {profile.name}
                  </button>
                )}

                {editingId !== profile.id && (
                  <span className="profile-actions">
                    <button
                      type="button"
                      title="Renommer"
                      onClick={() => {
                        setEditingId(profile.id);
                        setDraft(profile.name);
                        setConfirmId(null);
                      }}
                    >
                      <PencilLine size={13} />
                    </button>
                    <button
                      type="button"
                      title="Dupliquer"
                      onClick={() => onAction({ type: 'duplicate', id: profile.id })}
                    >
                      <Copy size={13} />
                    </button>
                    {confirmId === profile.id ? (
                      <>
                        <button
                          type="button"
                          title="Confirmer la suppression"
                          className="danger"
                          onClick={() => {
                            onAction({ type: 'delete', id: profile.id });
                            setConfirmId(null);
                          }}
                        >
                          <Check size={13} />
                        </button>
                        <button type="button" title="Annuler" onClick={() => setConfirmId(null)}>
                          <X size={13} />
                        </button>
                      </>
                    ) : (
                      <button
                        type="button"
                        title="Supprimer"
                        disabled={profiles.length <= 1}
                        onClick={() => setConfirmId(profile.id)}
                      >
                        <Trash2 size={13} />
                      </button>
                    )}
                  </span>
                )}
              </li>
            ))}
          </ul>

          {creating ? (
            <div className="profile-create-row">
              <input
                className="profile-input"
                placeholder="Nom du profil"
                value={draft}
                autoFocus
                maxLength={32}
                onChange={(event) => setDraft(event.target.value)}
                onKeyDown={(event) => {
                  if (event.key === 'Enter') commitCreate();
                  if (event.key === 'Escape') {
                    setCreating(false);
                    setDraft('');
                  }
                }}
              />
              <button type="button" className="btn btn-small" onClick={commitCreate}>
                Créer
              </button>
            </div>
          ) : (
            <button
              type="button"
              className="profile-add"
              onClick={() => {
                setCreating(true);
                setDraft('');
                setEditingId(null);
              }}
            >
              <Plus size={15} />
              Nouveau profil
            </button>
          )}
        </div>
      )}
    </div>
  );
}
