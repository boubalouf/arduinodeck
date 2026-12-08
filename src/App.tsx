import { Plus } from 'lucide-react';
import { useCallback, useEffect, useRef, useState } from 'react';
import type {
  AppSettings,
  AppState,
  ButtonConfig,
  ProfileAction,
  ToastPayload,
} from '../shared/types';
import { ActionLibrary } from './components/ActionLibrary';
import { ButtonGrid } from './components/ButtonGrid';
import { ConfigPanel } from './components/ConfigPanel';
import { ProfileMenu } from './components/ProfileMenu';
import { SettingsDialog } from './components/SettingsDialog';
import { TitleBar } from './components/TitleBar';
import { findActionTemplate } from './lib/actionLibrary';
import { api } from './lib/api';

type SettingsTab = 'general' | 'hardware' | 'config';

export default function App() {
  const [state, setState] = useState<AppState | null>(null);
  const [selectedId, setSelectedId] = useState<string | null>(null);
  const [runningId, setRunningId] = useState<string | null>(null);
  const [libraryOpen, setLibraryOpen] = useState(false);
  const [settingsOpen, setSettingsOpen] = useState(false);
  const [settingsTab, setSettingsTab] = useState<SettingsTab>('general');
  const [toasts, setToasts] = useState<(ToastPayload & { id: string })[]>([]);
  const flashTimer = useRef<number | null>(null);

  const pushToast = useCallback((payload: ToastPayload) => {
    const id = `${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
    setToasts((previous) => [...previous.slice(-2), { ...payload, id }]);
    window.setTimeout(() => {
      setToasts((previous) => previous.filter((toast) => toast.id !== id));
    }, 4500);
  }, []);

  const listApplications = useCallback(() => api.listApplications(), []);

  const flash = useCallback((buttonId: string) => {
    setRunningId(buttonId);
    if (flashTimer.current) window.clearTimeout(flashTimer.current);
    flashTimer.current = window.setTimeout(() => setRunningId(null), 800);
  }, []);

  useEffect(() => {
    let alive = true;

    api
      .getState()
      .then((initial) => {
        if (alive) setState(initial);
      })
      .catch((error: Error) => {
        if (alive) pushToast({ tone: 'error', message: `Chargement impossible : ${error.message}` });
      });

    const offState = api.onState((next) => setState(next));
    const offFired = api.onButtonFired((event) => flash(event.buttonId));
    const offToast = api.onToast(pushToast);
    const offAudio = api.onAudio((audio) => {
      setState((previous) => (previous ? { ...previous, audio } : previous));
    });

    return () => {
      alive = false;
      offState();
      offFired();
      offToast();
      offAudio();
      if (flashTimer.current) window.clearTimeout(flashTimer.current);
    };
  }, [flash, pushToast]);

  const activeProfileId = state?.config.activeProfileId;

  useEffect(() => {
    setSelectedId(null);
  }, [activeProfileId]);

  if (!state) {
    return (
      <div className="splash">
        <span className="brand-mark large" aria-hidden="true">
          {Array.from({ length: 12 }, (_, index) => (
            <i key={index} className={index % 5 === 0 ? 'lit' : ''} />
          ))}
        </span>
        <h1>ArduinoDeck</h1>
        <p>Chargement de la configuration…</p>
      </div>
    );
  }

  const config = state.config;
  const platform = state.status.platform;
  const profile =
    config.profiles.find((item) => item.id === config.activeProfileId) ?? config.profiles[0];
  const selectedIndex = profile.buttons.findIndex((button) => button.id === selectedId);
  const selectedButton = selectedIndex >= 0 ? profile.buttons[selectedIndex] : null;

  async function handleProfileAction(action: ProfileAction) {
    const next = await api.profileAction(action);
    setState(next);
  }

  async function handleButtonChange(patch: Partial<ButtonConfig>) {
    if (!selectedId) return;
    const next = await api.updateButton(selectedId, patch);
    setState(next);
  }

  async function handleMove(from: number, to: number) {
    const next = await api.moveButton(from, to);
    setState(next);
  }

  async function handleDropAction(index: number, templateId: string) {
    const template = findActionTemplate(templateId);
    const button = profile.buttons[index];
    if (!template || !button) return;

    const patch: Partial<ButtonConfig> = { action: template.action };
    // Une carte encore vierge adopte le nom, l'icône et la couleur de l'action déposée.
    if (!button.action) {
      patch.label = template.label;
      patch.icon = { type: 'library', name: template.icon };
      if (template.bgColor) patch.bgColor = template.bgColor;
    }

    const next = await api.updateButton(button.id, patch);
    setState(next);
    setSelectedId(button.id);
    setLibraryOpen(false);
  }

  async function handleTest(button: ButtonConfig | null) {
    if (!button?.action) {
      pushToast({ tone: 'info', message: 'Aucune action configurée sur ce bouton.' });
      return;
    }
    flash(button.id);
    await api.testAction(button.action);
  }

  async function handleSettings(patch: Partial<AppSettings>) {
    const next = await api.updateSettings(patch);
    setState(next);
  }

  async function handleKeyMap(index: number, key: string) {
    const next = await api.setKeyMap(index, key);
    setState(next);
  }

  async function handleReset(mode: 'defaults' | 'empty') {
    const next = await api.resetConfig(mode);
    setState(next);
    setSelectedId(null);
  }

  async function requestPermission() {
    const status = await api.requestPermission();
    setState((previous) => (previous ? { ...previous, status } : previous));
  }

  const activeActions = profile.buttons.filter((button) => button.action && !button.disabled).length;

  return (
    <div className="app" data-platform={platform}>
      <TitleBar
        status={state.status}
        platform={platform}
        onOpenSettings={(tab) => {
          setSettingsTab(tab);
          setSettingsOpen(true);
        }}
      />

      <div className="toolbar">
        <div className="toolbar-left">
          <span className="eyebrow">Profil actif</span>
          <ProfileMenu
            profiles={config.profiles}
            activeProfileId={config.activeProfileId}
            onAction={handleProfileAction}
          />
          <span className="toolbar-sep" />
          <button
            type="button"
            className={`btn btn-ghost library-toggle ${libraryOpen ? 'active' : ''}`}
            onClick={() => setLibraryOpen((open) => !open)}
            aria-pressed={libraryOpen}
          >
            <Plus size={15} />
            Actions
          </button>
        </div>
        <div className="toolbar-meta">
          <span>
            <strong>{activeActions}</strong> / 12 actions actives
          </span>
          <span className="toolbar-sep" />
          <span>Écoute F13 → F24</span>
        </div>
      </div>

      <main className="workspace">
        <section className="deck">
          <ButtonGrid
            buttons={profile.buttons}
            keyMap={config.keyMap}
            platform={platform}
            selectedId={selectedId}
            runningId={runningId}
            onSelect={(id) => setSelectedId((current) => (current === id ? null : id))}
            onMove={handleMove}
            onDropAction={(index, templateId) => void handleDropAction(index, templateId)}
            onTest={(id) => {
              const button = profile.buttons.find((item) => item.id === id) ?? null;
              void handleTest(button);
            }}
          />
          <p className="deck-hint">
            Glissez une action depuis la bibliothèque · glissez une carte pour réorganiser ·
            double-clic pour tester
          </p>
        </section>

        {libraryOpen ? (
          <ActionLibrary onClose={() => setLibraryOpen(false)} />
        ) : (
          <ConfigPanel
            key={selectedButton?.id ?? 'empty'}
            button={selectedButton}
            index={selectedIndex}
            keyName={selectedIndex >= 0 ? config.keyMap[selectedIndex] : '—'}
            platform={platform}
            audio={state.audio}
            onChange={handleButtonChange}
            onTest={() => void handleTest(selectedButton)}
            onClose={() => setSelectedId(null)}
            onPickApp={() => api.pickApplication()}
            onListApps={listApplications}
            onPickImage={() => api.pickImage()}
          />
        )}
      </main>

      {settingsOpen && (
        <SettingsDialog
          state={state}
          initialTab={settingsTab}
          onClose={() => setSettingsOpen(false)}
          onSettings={handleSettings}
          onRequestPermission={() => void requestPermission()}
          onOpenPermission={(pane) => void api.openPermissionSettings(pane)}
          onKeyMap={handleKeyMap}
          onReset={handleReset}
          onImport={() => api.importConfig()}
          onExport={() => api.exportConfig()}
          onOpenDataFolder={() => void api.openDataFolder()}
        />
      )}

      <div className="toasts" aria-live="polite">
        {toasts.map((toast) => (
          <div key={toast.id} className={`toast tone-${toast.tone}`}>
            <span className="toast-mark" aria-hidden="true" />
            {toast.message}
          </div>
        ))}
      </div>
    </div>
  );
}
