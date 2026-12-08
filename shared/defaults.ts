import type { AppSettings, ButtonConfig, Profile, RootConfig } from './types';

export const CONFIG_VERSION = 1;

export const DEFAULT_KEY_MAP = [
  'F13', 'F14', 'F15', 'F16', 'F17', 'F18', 'F19', 'F20', 'F21', 'F22', 'F23', 'F24',
];

export const DEFAULT_SETTINGS: AppSettings = {
  launchAtLogin: false,
  startMinimized: false,
  closeToTray: true,
  showOsd: true,
};

export const DEFAULT_BUTTON_COLOR = '#262626';
export const DEFAULT_LABELS = [
  'Bouton 1', 'Bouton 2', 'Bouton 3', 'Bouton 4',
  'Bouton 5', 'Bouton 6', 'Bouton 7', 'Bouton 8',
  'Bouton 9', 'Bouton 10', 'Bouton 11', 'Bouton 12',
];

export function makeButton(index: number, overrides: Partial<ButtonConfig> = {}): ButtonConfig {
  return {
    id: `btn-${index + 1}`,
    label: DEFAULT_LABELS[index] ?? `Bouton ${index + 1}`,
    icon: null,
    bgColor: DEFAULT_BUTTON_COLOR,
    action: null,
    disabled: false,
    notify: true,
    ...overrides,
  };
}

/** 12 boutons neutres : aucune action n'est préremplie. */
export function makeEmptyButtons(): ButtonConfig[] {
  return Array.from({ length: 12 }, (_, index) => makeButton(index));
}

export function makeProfile(name = 'Profil principal', buttons?: ButtonConfig[]): Profile {
  const now = new Date().toISOString();
  return {
    id: `profile-${Math.random().toString(36).slice(2, 10)}`,
    name,
    buttons: buttons ?? makeEmptyButtons(),
    createdAt: now,
    updatedAt: now,
  };
}

export function makeDefaultConfig(): RootConfig {
  const profile = makeProfile();
  return {
    version: CONFIG_VERSION,
    activeProfileId: profile.id,
    profiles: [profile],
    settings: { ...DEFAULT_SETTINGS },
    keyMap: [...DEFAULT_KEY_MAP],
  };
}

/** Configuration vierge : 12 boutons sans action (utilisée par « Réinitialiser »). */
export function makeEmptyConfig(): RootConfig {
  const profile = makeProfile('Nouveau profil', makeEmptyButtons());
  return {
    version: CONFIG_VERSION,
    activeProfileId: profile.id,
    profiles: [profile],
    settings: { ...DEFAULT_SETTINGS },
    keyMap: [...DEFAULT_KEY_MAP],
  };
}
