import {
  AlertTriangle,
  Check,
  Cpu,
  Database,
  Download,
  FolderOpen,
  Info,
  RotateCcw,
  Settings as SettingsIcon,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import { useEffect, useState } from 'react';
import { ACTION_TYPES } from '../../shared/actionMeta';
import { HARDWARE_KEYS } from '../../shared/keys';
import type {
  AppSettings,
  AppState,
  HardwareKeyEvent,
  ImportResult,
} from '../../shared/types';
import { api } from '../lib/api';
import { Switch } from './Switch';

type Tab = 'general' | 'hardware' | 'config';

interface SettingsDialogProps {
  state: AppState;
  initialTab?: Tab;
  onClose: () => void;
  onSettings: (patch: Partial<AppSettings>) => void;
  onRequestPermission: () => void;
  onOpenPermission: (pane: 'accessibility' | 'input-monitoring') => void;
  onKeyMap: (index: number, key: string) => void;
  onReset: (mode: 'defaults' | 'empty') => void;
  onImport: () => Promise<ImportResult>;
  onExport: () => Promise<ImportResult>;
  onOpenDataFolder: () => void;
}

export function SettingsDialog({
  state,
  initialTab = 'general',
  onClose,
  onSettings,
  onRequestPermission,
  onOpenPermission,
  onKeyMap,
  onReset,
  onImport,
  onExport,
  onOpenDataFolder,
}: SettingsDialogProps) {
  const [tab, setTab] = useState<Tab>(initialTab);
  const [testMode, setTestMode] = useState(false);
  const [events, setEvents] = useState<HardwareKeyEvent[]>([]);
  const [notice, setNotice] = useState<{ tone: 'ok' | 'error'; message: string } | null>(null);
  const [confirmReset, setConfirmReset] = useState<'defaults' | 'empty' | null>(null);
  const [busy, setBusy] = useState(false);

  const { config, status } = state;
  const settings = config.settings;
  const platform = status.platform;
  const isMac = platform === 'darwin';

  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [onClose]);

  useEffect(() => {
    if (!testMode) return;
    setEvents([]);
    void api.setHardwareTest(true);
    const off = api.onHardwareKey((event) => {
      setEvents((previous) => [event, ...previous].slice(0, 5));
    });
    return () => {
      off();
      void api.setHardwareTest(false);
    };
  }, [testMode]);

  async function handleExport() {
    setBusy(true);
    try {
      const result = await onExport();
      if (result.ok) setNotice({ tone: 'ok', message: `Configuration exportée${result.path ? ` : ${result.path}` : ''}` });
      else if (!result.canceled) setNotice({ tone: 'error', message: result.error ?? 'Export impossible.' });
    } finally {
      setBusy(false);
    }
  }

  async function handleImport() {
    setBusy(true);
    try {
      const result = await onImport();
      if (result.ok) setNotice({ tone: 'ok', message: `Configuration importée${result.path ? ` depuis ${result.path}` : ''}` });
      else if (!result.canceled) setNotice({ tone: 'error', message: result.error ?? 'Import impossible.' });
    } finally {
      setBusy(false);
    }
  }

  function handleReset(mode: 'defaults' | 'empty') {
    onReset(mode);
    setConfirmReset(null);
    setNotice({
      tone: 'ok',
      message: mode === 'defaults' ? 'Configuration d’origine restaurée.' : 'Les 12 boutons ont été réinitialisés.',
    });
  }

  const permissionLabel =
    status.permission === 'granted'
      ? 'Autorisé'
      : status.permission === 'denied'
        ? 'Refusé'
        : status.permission === 'not-required'
          ? 'Non requis'
          : 'Inconnu';

  return (
    <div
      className="modal-backdrop"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) onClose();
      }}
    >
      <div className="settings-modal" role="dialog" aria-modal="true" aria-label="Paramètres ArduinoDeck">
        <nav className="settings-nav">
          <div className="settings-brand">
            <span className="brand-mark small" aria-hidden="true">
              {Array.from({ length: 9 }, (_, index) => (
                <i key={index} className={index === 0 ? 'lit' : ''} />
              ))}
            </span>
            <strong>Paramètres</strong>
          </div>

          <button
            type="button"
            className={`nav-item ${tab === 'general' ? 'active' : ''}`}
            onClick={() => setTab('general')}
          >
            <SettingsIcon size={16} />
            Général
          </button>
          <button
            type="button"
            className={`nav-item ${tab === 'hardware' ? 'active' : ''}`}
            onClick={() => setTab('hardware')}
          >
            <Cpu size={16} />
            Matériel
          </button>
          <button
            type="button"
            className={`nav-item ${tab === 'config' ? 'active' : ''}`}
            onClick={() => setTab('config')}
          >
            <Database size={16} />
            Configuration
          </button>

          <div className="settings-nav-foot">
            <span>ArduinoDeck</span>
            <span>v{state.appVersion}</span>
          </div>
        </nav>

        <div className="settings-content">
          <header className="modal-head">
            <div>
              <span className="eyebrow">ArduinoDeck</span>
              <h2>
                {tab === 'general' ? 'Général' : tab === 'hardware' ? 'Matériel & clavier' : 'Configuration'}
              </h2>
            </div>
            <button type="button" className="icon-button" onClick={onClose} aria-label="Fermer">
              <X size={17} />
            </button>
          </header>

          <div className="settings-body">
            {tab === 'general' && (
              <>
                <section className="settings-card">
                  <h3>Démarrage</h3>
                  <div className="setting-row">
                    <div>
                      <strong>Lancer au démarrage</strong>
                      <p>ArduinoDeck démarre avec votre session utilisateur.</p>
                    </div>
                    <Switch
                      checked={settings.launchAtLogin}
                      onChange={(value) => onSettings({ launchAtLogin: value })}
                      label="Lancer au démarrage"
                    />
                  </div>
                  <div className="setting-row">
                    <div>
                      <strong>Démarrer en arrière-plan</strong>
                      <p>L’interface reste fermée, l’écoute démarre immédiatement.</p>
                    </div>
                    <Switch
                      checked={settings.startMinimized}
                      onChange={(value) => onSettings({ startMinimized: value })}
                      label="Démarrer en arrière-plan"
                    />
                  </div>
                </section>

                <section className="settings-card">
                  <h3>Fenêtre et retours</h3>
                  <div className="setting-row">
                    <div>
                      <strong>Réduire à la fermeture</strong>
                      <p>
                        La fenêtre rejoint la barre système. L’écoute du clavier reste active dans
                        tous les cas.
                      </p>
                    </div>
                    <Switch
                      checked={settings.closeToTray}
                      onChange={(value) => onSettings({ closeToTray: value })}
                      label="Réduire à la fermeture"
                    />
                  </div>
                  <div className="setting-row">
                    <div>
                      <strong>Notifications à l’écran</strong>
                      <p>OSD discret de 1,5 s pour le volume, le micro et les erreurs.</p>
                    </div>
                    <Switch
                      checked={settings.showOsd}
                      onChange={(value) => onSettings({ showOsd: value })}
                      label="Notifications à l’écran"
                    />
                  </div>
                </section>

                <section className="settings-card">
                  <h3>Actions disponibles</h3>
                  <div className="tag-list">
                    {ACTION_TYPES.map((type) => (
                      <span key={type.type} className="tag">
                        {type.label}
                      </span>
                    ))}
                  </div>
                  <p className="field-hint">
                    Chaque bouton exécute une action indépendante. Les raccourcis s’adaptent
                    automatiquement ({isMac ? 'Cmd' : 'Ctrl'}).
                  </p>
                </section>
              </>
            )}

            {tab === 'hardware' && (
              <>
                <section className="settings-card">
                  <div className="row-between">
                    <div>
                      <h3>Écoute globale du clavier</h3>
                      <p className="field-hint">
                        Les touches F13 à F24 sont captées même quand ArduinoDeck est en arrière-plan.
                      </p>
                    </div>
                    <span className={`badge ${status.running ? 'ok' : 'danger'}`}>
                      {status.running ? 'Active' : 'Inactive'}
                    </span>
                  </div>
                  {status.error && (
                    <p className="field-error">
                      <AlertTriangle size={14} />
                      {status.error}
                    </p>
                  )}
                  <div className="status-meta">
                    <span>Plateforme : {platform === 'darwin' ? 'macOS' : platform === 'win32' ? 'Windows' : platform}</span>
                    <span>Autorisation : {permissionLabel}</span>
                  </div>
                </section>

                <section className="settings-card">
                  <h3>Autorisations système</h3>
                  {isMac ? (
                    <>
                      <p className="field-hint">
                        macOS exige l’autorisation Accessibilité pour écouter les touches globalement
                        et pour envoyer des raccourcis. Après activation, relancez l’application.
                      </p>
                      <div className="button-row">
                        <button type="button" className="btn btn-primary" onClick={onRequestPermission}>
                          Demander l’accès
                        </button>
                        <button
                          type="button"
                          className="btn btn-ghost"
                          onClick={() => onOpenPermission('accessibility')}
                        >
                          Accessibilité
                        </button>
                        <button
                          type="button"
                          className="btn btn-ghost"
                          onClick={() => onOpenPermission('input-monitoring')}
                        >
                          Surveillance de l’entrée
                        </button>
                      </div>
                    </>
                  ) : (
                    <p className="field-hint">
                      Windows ne demande aucune autorisation pour l’écoute globale du clavier.
                      L’application fonctionne sans élévation de privilèges.
                    </p>
                  )}
                </section>

                <section className="settings-card">
                  <div className="row-between">
                    <div>
                      <h3>Tester les touches</h3>
                      <p className="field-hint">
                        Activez le test puis appuyez sur les boutons physiques. Les actions ne sont pas
                        exécutées pendant le test.
                      </p>
                    </div>
                    <Switch checked={testMode} onChange={setTestMode} label="Mode test" />
                  </div>

                  {testMode && (
                    <div className="key-monitor">
                      {events.length === 0 ? (
                        <p className="key-monitor-empty">En attente d’une touche F13 à F24…</p>
                      ) : (
                        events.map((event, index) => (
                          <div className="key-event" key={`${event.keycode}-${index}`}>
                            <span className="key-event-code">{event.key ?? `Code ${event.keycode}`}</span>
                            <span className="key-event-target">
                              {event.buttonIndex !== null
                                ? `Bouton ${event.buttonIndex + 1}`
                                : 'Non associé'}
                            </span>
                          </div>
                        ))
                      )}
                    </div>
                  )}
                </section>

                <section className="settings-card">
                  <h3>Correspondance touches → boutons</h3>
                  <div className="keymap-grid">
                    {config.keyMap.map((key, index) => (
                      <label className="keymap-row" key={index}>
                        <span>
                          Bouton {String(index + 1).padStart(2, '0')}
                          <small>{config.profiles.find((p) => p.id === config.activeProfileId)?.buttons[index]?.label}</small>
                        </span>
                        <select value={key} onChange={(event) => onKeyMap(index, event.target.value)}>
                          {HARDWARE_KEYS.map((candidate) => (
                            <option key={candidate} value={candidate}>
                              {candidate}
                            </option>
                          ))}
                        </select>
                      </label>
                    ))}
                  </div>
                  <p className="field-hint">
                    Un changement de touche permute les deux correspondances pour éviter les doublons.
                  </p>
                </section>

                <section className="settings-card">
                  <div className="row-label">
                    <Info size={16} />
                    <h3>Câblage Arduino Micro</h3>
                  </div>
                  <p className="field-hint">
                    L’Arduino Micro est reconnu comme clavier USB HID. Chaque bouton envoie une touche
                    F13 à F24 : aucun pilote supplémentaire ni port série n’est nécessaire.
                  </p>
                </section>
              </>
            )}

            {tab === 'config' && (
              <>
                <section className="settings-card">
                  <h3>Sauvegarde</h3>
                  <p className="field-hint">
                    La configuration est enregistrée automatiquement dans le dossier de données de
                    l’application, avec sauvegarde de secours et écriture atomique.
                  </p>
                  <div className="button-row">
                    <button type="button" className="btn" onClick={handleExport} disabled={busy}>
                      <Download size={15} />
                      Exporter
                    </button>
                    <button type="button" className="btn" onClick={handleImport} disabled={busy}>
                      <Upload size={15} />
                      Importer
                    </button>
                    <button type="button" className="btn btn-ghost" onClick={onOpenDataFolder}>
                      <FolderOpen size={15} />
                      Dossier de configuration
                    </button>
                  </div>
                  {notice && (
                    <p className={`notice tone-${notice.tone}`}>
                      {notice.tone === 'ok' ? <Check size={14} /> : <AlertTriangle size={14} />}
                      {notice.message}
                    </p>
                  )}
                </section>

                <section className="settings-card">
                  <h3>Profils</h3>
                  <p className="field-hint">
                    {config.profiles.length} profil{config.profiles.length > 1 ? 's' : ''} enregistré
                    {config.profiles.length > 1 ? 's' : ''}. Chaque profil possède ses 12 boutons.
                  </p>
                  <div className="tag-list">
                    {config.profiles.map((profile) => (
                      <span
                        key={profile.id}
                        className={`tag ${profile.id === config.activeProfileId ? 'active' : ''}`}
                      >
                        {profile.name}
                      </span>
                    ))}
                  </div>
                </section>

                <section className="settings-card danger-zone">
                  <h3>Réinitialisation</h3>

                  <div className="danger-row">
                    <div>
                      <strong>Réinitialiser les boutons</strong>
                      <p>Les 12 boutons du profil actif sont vidés de leurs actions.</p>
                    </div>
                    {confirmReset === 'empty' ? (
                      <div className="confirm-row">
                        <button type="button" className="btn btn-small btn-danger" onClick={() => handleReset('empty')}>
                          Confirmer
                        </button>
                        <button type="button" className="btn btn-small btn-ghost" onClick={() => setConfirmReset(null)}>
                          Annuler
                        </button>
                      </div>
                    ) : (
                      <button
                        type="button"
                        className="btn btn-small btn-danger-ghost"
                        onClick={() => setConfirmReset('empty')}
                      >
                        <RotateCcw size={14} />
                        Réinitialiser
                      </button>
                    )}
                  </div>

                  <div className="danger-row">
                    <div>
                      <strong>Restaurer la configuration d’origine</strong>
                      <p>Profils, boutons et préférences sont remplacés.</p>
                    </div>
                    {confirmReset === 'defaults' ? (
                      <div className="confirm-row">
                        <button type="button" className="btn btn-small btn-danger" onClick={() => handleReset('defaults')}>
                          Confirmer
                        </button>
                        <button type="button" className="btn btn-small btn-ghost" onClick={() => setConfirmReset(null)}>
                          Annuler
                        </button>
                      </div>
                    ) : (
                      <button
                        type="button"
                        className="btn btn-small btn-danger-ghost"
                        onClick={() => setConfirmReset('defaults')}
                      >
                        <Trash2 size={14} />
                        Restaurer
                      </button>
                    )}
                  </div>
                </section>
              </>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}
