import { Minus, Settings, X } from 'lucide-react';
import type { ListenerStatus } from '../../shared/types';
import { api } from '../lib/api';

function statusMeta(status: ListenerStatus): { tone: string; label: string } {
  if (status.permission === 'denied') return { tone: 'warn', label: 'Autorisation requise' };
  if (!status.running) return { tone: 'danger', label: 'Écoute inactive' };
  return { tone: 'ok', label: 'Écoute active' };
}

interface TitleBarProps {
  status: ListenerStatus;
  platform: string;
  onOpenSettings: (tab: 'general' | 'hardware') => void;
}

export function TitleBar({ status, platform, onOpenSettings }: TitleBarProps) {
  const isMac = platform === 'darwin';
  const meta = statusMeta(status);

  return (
    <header className="titlebar">
      {isMac && (
        <div className="traffic-lights no-drag">
          <button className="traffic close" onClick={() => api.closeWindow()} aria-label="Fermer" />
          <button className="traffic minimize" onClick={() => api.minimizeWindow()} aria-label="Réduire" />
          <span className="traffic disabled" aria-hidden="true" />
        </div>
      )}

      <div className="brand">
        <span className="brand-mark" aria-hidden="true">
          {Array.from({ length: 12 }, (_, index) => (
            <i key={index} className={index === 0 ? 'lit' : index === 4 ? 'mint' : ''} />
          ))}
        </span>
        <span className="brand-text">
          <strong>ArduinoDeck</strong>
          <small>Contrôleur 12 boutons</small>
        </span>
      </div>

      <div className="titlebar-right no-drag">
        <button
          className={`status-pill tone-${meta.tone}`}
          onClick={() => onOpenSettings('hardware')}
          title={status.error ?? 'Ouvrir les paramètres matériel'}
          type="button"
        >
          <span className="status-dot" aria-hidden="true" />
          {meta.label}
        </button>

        <button
          className="icon-button"
          onClick={() => onOpenSettings('general')}
          title="Paramètres"
          aria-label="Paramètres"
          type="button"
        >
          <Settings size={18} />
        </button>

        {!isMac && (
          <div className="window-controls">
            <button
              className="window-button"
              onClick={() => api.minimizeWindow()}
              aria-label="Réduire"
              title="Réduire"
              type="button"
            >
              <Minus size={16} />
            </button>
            <button
              className="window-button close"
              onClick={() => api.closeWindow()}
              aria-label="Fermer"
              title="Fermer"
              type="button"
            >
              <X size={16} />
            </button>
          </div>
        )}
      </div>
    </header>
  );
}
