import { AlertTriangle, Check, FolderOpen, Mic, RotateCcw, X, Zap } from 'lucide-react';
import { useEffect, useState } from 'react';
import {
  ACTION_TYPES,
  COLOR_PRESETS,
  MEDIA_OPTIONS,
  SHORTCUT_PRESETS,
  VOLUME_OPTIONS,
} from '../../shared/actionMeta';
import { isButtonConfigured, resetButtonPatch, validateUrl } from '../../shared/config';
import type {
  ActionConfig,
  ActionType,
  AudioState,
  ButtonConfig,
  InstalledApplication,
} from '../../shared/types';
import { defaultAction } from '../lib/actionDefaults';
import { LibraryGlyph } from '../lib/icons';
import { ActionIcon } from './ActionIcon';
import { AppPicker } from './AppPicker';
import { IconPicker } from './IconPicker';
import { ShortcutRecorder } from './ShortcutRecorder';
import { Switch } from './Switch';

interface ConfigPanelProps {
  button: ButtonConfig | null;
  index: number;
  keyName: string;
  platform: string;
  audio: AudioState | null;
  onChange: (patch: Partial<ButtonConfig>) => void;
  onTest: () => void;
  onClose: () => void;
  onPickApp: () => Promise<InstalledApplication | null>;
  onListApps: () => Promise<InstalledApplication[]>;
  onPickImage: () => Promise<string | null>;
}

export function ConfigPanel({
  button,
  index,
  keyName,
  platform,
  audio,
  onChange,
  onTest,
  onClose,
  onPickApp,
  onListApps,
  onPickImage,
}: ConfigPanelProps) {
  const [label, setLabel] = useState(button?.label ?? '');
  const [iconOpen, setIconOpen] = useState(false);
  const [appPickerOpen, setAppPickerOpen] = useState(false);
  const [confirmReset, setConfirmReset] = useState(false);

  // Le champ suit la configuration (import, changement de profil ou renommage externe).
  useEffect(() => {
    setLabel(button?.label ?? '');
  }, [button?.id, button?.label]);

  if (!button) {
    return (
      <aside className="panel panel-empty">
        <div className="empty-glyph">
          <LibraryGlyph name="LayoutGrid" size={30} />
        </div>
        <h2>Aucun bouton sélectionné</h2>
        <p>
          Cliquez sur une carte pour modifier son nom, son icône et l’action déclenchée par la
          touche physique correspondante.
        </p>
        <ul className="empty-tips">
          <li>Ouvrez « Actions » et glissez une action sur une carte.</li>
          <li>Glissez-déposez une carte pour la déplacer.</li>
          <li>Double-cliquez pour tester immédiatement l’action.</li>
          <li>Les touches écoutées sont F13 à F24.</li>
        </ul>
      </aside>
    );
  }

  const action = button.action;

  function resetButton() {
    onChange(resetButtonPatch(index));
  }

  function requestReset() {
    if (!button) return;
    if (isButtonConfigured(button, index)) setConfirmReset(true);
    else resetButton();
  }

  function applyApplication(picked: InstalledApplication) {
    const patch: Partial<ButtonConfig> = {
      action: {
        type: 'app',
        path: picked.path,
        args: action?.type === 'app' ? action.args : '',
      },
      // Le logo de l'application devient l'icône du bouton.
      icon: picked.icon ? { type: 'image', dataUrl: picked.icon } : button?.icon ?? null,
    };
    if (/^Bouton \d+$/.test(button?.label ?? '')) patch.label = picked.name;
    onChange(patch);
    setAppPickerOpen(false);
  }

  return (
    <>
      <aside className="panel">
        <header className="panel-head">
          <div>
            <span className="eyebrow">
              Bouton {String(index + 1).padStart(2, '0')}
            </span>
            <h2>{button.label}</h2>
          </div>
          <div className="panel-head-right">
            <span className="key-pill">{keyName}</span>
            <button type="button" className="icon-button" onClick={onClose} aria-label="Fermer le panneau">
              <X size={16} />
            </button>
          </div>
        </header>

        <div className="panel-body">
          <div className="field">
            <label htmlFor="button-label">Nom du bouton</label>
            <input
              id="button-label"
              value={label}
              maxLength={40}
              placeholder="Ex. Micro"
              onChange={(event) => setLabel(event.target.value)}
              onBlur={() => {
                const clean = label.trim();
                if (clean && clean !== button.label) onChange({ label: clean });
              }}
              onKeyDown={(event) => {
                if (event.key === 'Enter') (event.target as HTMLInputElement).blur();
              }}
            />
          </div>

          <div className="field">
            <label htmlFor="button-action">Action</label>
            <select
              id="button-action"
              value={action?.type ?? 'none'}
              onChange={(event) => {
                const value = event.target.value;
                if (value === 'none') requestReset();
                else onChange({ action: defaultAction(value as ActionType) });
              }}
            >
              <option value="none">Aucune action</option>
              {ACTION_TYPES.map((type) => (
                <option key={type.type} value={type.type}>
                  {type.label}
                </option>
              ))}
            </select>
          </div>

          {action && (
            <ActionFields
              action={action}
              platform={platform}
              audio={audio}
              onChangeAction={(next) => onChange({ action: next })}
              onChooseApp={() => setAppPickerOpen(true)}
            />
          )}

          <div className="field">
            <label>Icône</label>
            <button type="button" className="icon-select" onClick={() => setIconOpen(true)}>
              <span className="icon-select-preview" style={{ background: button.bgColor }}>
                <ActionIcon icon={button.icon} size={24} />
              </span>
              <span className="icon-select-copy">
                <strong>Changer l’icône</strong>
                <small>Bibliothèque, emoji ou image importée</small>
              </span>
            </button>
          </div>

          <div className="field">
            <label>Couleur de fond</label>
            <div className="color-row">
              {COLOR_PRESETS.map((color) => (
                <button
                  key={color}
                  type="button"
                  className={`color-swatch ${button.bgColor.toLowerCase() === color.toLowerCase() ? 'active' : ''}`}
                  style={{ background: color }}
                  title={color}
                  aria-label={`Couleur ${color}`}
                  onClick={() => onChange({ bgColor: color })}
                />
              ))}
              <label className="color-custom" title="Couleur personnalisée">
                <input
                  type="color"
                  value={button.bgColor}
                  onChange={(event) => onChange({ bgColor: event.target.value.toUpperCase() })}
                />
                <span>+</span>
              </label>
            </div>
          </div>

          <div className="field-row">
            <div>
              <span className="field-title">Bouton actif</span>
              <p className="field-hint">Désactivé, la touche est ignorée.</p>
            </div>
            <Switch
              checked={!button.disabled}
              onChange={(checked) => onChange({ disabled: !checked })}
              label="Bouton actif"
            />
          </div>

          <div className="field-row">
            <div>
              <span className="field-title">Notification à l’écran</span>
              <p className="field-hint">
                Masque l’OSD de confirmation pour cette action ; les erreurs restent affichées.
              </p>
            </div>
            <Switch
              checked={button.notify !== false}
              onChange={(checked) => onChange({ notify: checked })}
              label="Notification à l’écran"
            />
          </div>
        </div>

        <footer className={`panel-foot ${confirmReset ? 'reset-confirming' : ''}`}>
          {confirmReset ? (
            <>
              <span className="reset-question">Réinitialiser cette carte ?</span>
              <button
                type="button"
                className="btn btn-small btn-danger"
                onClick={() => {
                  setConfirmReset(false);
                  resetButton();
                }}
              >
                Confirmer
              </button>
              <button
                type="button"
                className="btn btn-small btn-ghost"
                onClick={() => setConfirmReset(false)}
              >
                Annuler
              </button>
            </>
          ) : (
            <>
              <button type="button" className="btn btn-primary" onClick={onTest} disabled={!action}>
                <Zap size={16} />
                Tester l’action
              </button>
              <button
                type="button"
                className="btn btn-danger-ghost"
                onClick={requestReset}
                title="Supprime l’action et remet la carte à zéro"
              >
                <RotateCcw size={15} />
                Réinitialiser
              </button>
            </>
          )}
        </footer>
      </aside>

      {iconOpen && (
        <IconPicker
          icon={button.icon}
          onClose={() => setIconOpen(false)}
          onSelect={(icon) => {
            onChange({ icon });
            setIconOpen(false);
          }}
          onPickImage={onPickImage}
        />
      )}

      {appPickerOpen && action?.type === 'app' && (
        <AppPicker
          currentPath={action.path}
          onClose={() => setAppPickerOpen(false)}
          onSelect={applyApplication}
          onBrowse={onPickApp}
          onList={onListApps}
        />
      )}
    </>
  );
}

interface ActionFieldsProps {
  action: ActionConfig;
  platform: string;
  audio: AudioState | null;
  onChangeAction: (action: ActionConfig) => void;
  onChooseApp: () => void;
}

function ActionFields({ action, platform, audio, onChangeAction, onChooseApp }: ActionFieldsProps) {
  if (action.type === 'media') {
    return (
      <div className="field">
        <label>Commande audio</label>
        <div className="segment-grid">
          {MEDIA_OPTIONS.map((option) => (
            <button
              key={option.value}
              type="button"
              className={`segment ${action.command === option.value ? 'active' : ''}`}
              onClick={() => onChangeAction({ type: 'media', command: option.value })}
            >
              <LibraryGlyph name={option.icon} size={18} />
              {option.label}
            </button>
          ))}
        </div>
      </div>
    );
  }

  if (action.type === 'volume') {
    return (
      <div className="field">
        <label>Commande de volume</label>
        <div className="segment-grid">
          {VOLUME_OPTIONS.map((option) => (
            <button
              key={option.value}
              type="button"
              className={`segment ${action.command === option.value ? 'active' : ''}`}
              onClick={() => onChangeAction({ type: 'volume', command: option.value })}
            >
              <LibraryGlyph name={option.icon} size={18} />
              {option.label}
            </button>
          ))}
        </div>
      </div>
    );
  }

  if (action.type === 'mic') {
    const micLabel =
      audio?.micMuted === null || audio?.micMuted === undefined
        ? 'État indisponible'
        : audio.micMuted
          ? 'Microphone coupé'
          : 'Microphone actif';
    return (
      <div className="settings-card compact">
        <div className="row-between">
          <div className="row-label">
            <Mic size={16} />
            <div>
              <strong>Basculer le microphone</strong>
              <small>Coupe ou rétablit l’entrée audio par défaut.</small>
            </div>
          </div>
          <span className={`badge ${audio?.micMuted ? 'danger' : 'ok'}`}>{micLabel}</span>
        </div>
      </div>
    );
  }

  if (action.type === 'shortcut') {
    return (
      <div className="field">
        <label>Raccourci clavier</label>
        <div className="chip-row">
          {SHORTCUT_PRESETS.map((preset) => (
            <button
              key={preset.label}
              type="button"
              className="chip"
              onClick={() => onChangeAction({ type: 'shortcut', chord: preset.chord })}
            >
              {preset.label}
            </button>
          ))}
        </div>
        <ShortcutRecorder
          chord={action.chord}
          platform={platform}
          onChange={(chord) => onChangeAction({ type: 'shortcut', chord })}
        />
      </div>
    );
  }

  if (action.type === 'app') {
    return (
      <>
        <div className="field">
          <label>Application</label>
          <div className="input-with-button">
            <input value={action.path} readOnly placeholder="Aucune application sélectionnée" />
            <button type="button" className="btn btn-ghost" onClick={onChooseApp}>
              <FolderOpen size={16} />
              Choisir…
            </button>
          </div>
        </div>
        <div className="field">
          <label htmlFor="app-args">Arguments de lancement</label>
          <input
            id="app-args"
            value={action.args}
            placeholder="--profile=jeu  (facultatif)"
            onChange={(event) =>
              onChangeAction({ type: 'app', path: action.path, args: event.target.value.slice(0, 512) })
            }
          />
        </div>
      </>
    );
  }

  return <UrlField action={action} onChange={onChangeAction} />;
}

function UrlField({
  action,
  onChange,
}: {
  action: Extract<ActionConfig, { type: 'url' }>;
  onChange: (action: ActionConfig) => void;
}) {
  const [value, setValue] = useState(action.url);
  const [error, setError] = useState<string | null>(null);
  const validation = value.trim() ? validateUrl(value) : null;

  function commit(raw: string) {
    if (!raw.trim()) {
      setError(null);
      onChange({ type: 'url', url: '' });
      return;
    }
    const result = validateUrl(raw);
    if (!result.ok) {
      setError(result.error ?? 'URL invalide.');
      return;
    }
    setError(null);
    onChange({ type: 'url', url: result.url });
  }

  return (
    <div className="field">
      <label htmlFor="button-url">Adresse du site</label>
      <div className={`input-with-status ${error ? 'invalid' : validation?.ok ? 'valid' : ''}`}>
        <input
          id="button-url"
          value={value}
          placeholder="https://exemple.com"
          spellCheck={false}
          onChange={(event) => {
            const next = event.target.value;
            setValue(next);
            setError(null);
            const result = validateUrl(next);
            if (result.ok) onChange({ type: 'url', url: result.url });
          }}
          onBlur={() => commit(value)}
        />
        {validation?.ok && <Check size={16} className="valid-mark" />}
      </div>
      {error ? (
        <p className="field-error">
          <AlertTriangle size={14} />
          {error}
        </p>
      ) : (
        <p className="field-hint">Les adresses http(s) valides sont enregistrées automatiquement.</p>
      )}
    </div>
  );
}
