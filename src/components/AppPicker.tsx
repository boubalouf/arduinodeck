import { AppWindow, FolderOpen, Search, X } from 'lucide-react';
import { useEffect, useMemo, useState } from 'react';
import type { InstalledApplication } from '../../shared/types';

interface AppPickerProps {
  currentPath: string;
  onClose: () => void;
  onSelect: (application: InstalledApplication) => void;
  onBrowse: () => Promise<InstalledApplication | null>;
  onList: () => Promise<InstalledApplication[]>;
}

export function AppPicker({ currentPath, onClose, onSelect, onBrowse, onList }: AppPickerProps) {
  const [applications, setApplications] = useState<InstalledApplication[]>([]);
  const [query, setQuery] = useState('');
  const [loading, setLoading] = useState(true);
  const [browsing, setBrowsing] = useState(false);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    let alive = true;
    onList()
      .then((items) => {
        if (!alive) return;
        setApplications(items);
        setLoading(false);
      })
      .catch((cause: Error) => {
        if (!alive) return;
        setError(`Impossible de lister les applications : ${cause.message}`);
        setLoading(false);
      });
    return () => {
      alive = false;
    };
  }, [onList]);

  const filtered = useMemo(() => {
    const needle = query.trim().toLowerCase();
    if (!needle) return applications;
    return applications.filter((application) => application.name.toLowerCase().includes(needle));
  }, [applications, query]);

  async function browse() {
    setBrowsing(true);
    try {
      const picked = await onBrowse();
      if (picked) onSelect(picked);
    } finally {
      setBrowsing(false);
    }
  }

  return (
    <div
      className="modal-backdrop"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) onClose();
      }}
    >
      <div className="icon-modal app-picker" role="dialog" aria-modal="true" aria-label="Choisir une application">
        <header className="modal-head">
          <div>
            <span className="eyebrow">Action</span>
            <h2>Choisir une application</h2>
          </div>
          <div className="modal-head-right">
            <button type="button" className="icon-button" onClick={onClose} aria-label="Fermer">
              <X size={17} />
            </button>
          </div>
        </header>

        <div className="app-picker-body">
          <div className="search-field">
            <Search size={16} />
            <input
              type="search"
              value={query}
              autoFocus
              placeholder="Rechercher une application…"
              onChange={(event) => setQuery(event.target.value)}
            />
          </div>

          {loading ? (
            <p className="app-picker-empty">Recherche des applications installées…</p>
          ) : (
            <div className="app-list">
              {filtered.map((application) => (
                <button
                  key={application.path}
                  type="button"
                  className={`app-row ${application.path === currentPath ? 'current' : ''}`}
                  title={application.path}
                  onClick={() => onSelect(application)}
                >
                  <span className="app-row-icon">
                    {application.icon ? (
                      <img src={application.icon} alt="" draggable={false} />
                    ) : (
                      <AppWindow size={20} />
                    )}
                  </span>
                  <span className="app-row-copy">
                    <strong>{application.name}</strong>
                    <small>{application.path}</small>
                  </span>
                  {application.path === currentPath && <span className="badge ok">Actuelle</span>}
                </button>
              ))}
              {filtered.length === 0 && (
                <p className="app-picker-empty">
                  {applications.length === 0
                    ? 'Aucune application détectée automatiquement. Utilisez « Parcourir ».'
                    : 'Aucune application ne correspond à cette recherche.'}
                </p>
              )}
            </div>
          )}

          {error && <p className="field-error">{error}</p>}

          <div className="app-picker-foot">
            <p className="field-hint">Le logo de l’application remplace l’icône du bouton.</p>
            <button type="button" className="btn btn-ghost" onClick={browse} disabled={browsing}>
              <FolderOpen size={15} />
              {browsing ? 'Ouverture…' : 'Parcourir…'}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
