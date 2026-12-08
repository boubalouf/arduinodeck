import type {
  ActionConfig,
  AppSettings,
  ButtonConfig,
  IconSpec,
  Profile,
  RootConfig,
} from './types';
import {
  CONFIG_VERSION,
  DEFAULT_BUTTON_COLOR,
  DEFAULT_KEY_MAP,
  DEFAULT_LABELS,
  DEFAULT_SETTINGS,
  makeDefaultConfig,
  makeButton,
} from './defaults';
import { HARDWARE_KEYS, KEY_NAMES, MODIFIERS, sanitizeChord } from './keys';
import { newId } from './profiles';

const MAX_IMAGE_DATA_URL = 1_600_000;
const ISO_DATE = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}/;

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === 'object' && value !== null && !Array.isArray(value);

const cleanText = (value: unknown, max: number): string =>
  typeof value === 'string' ? value.replace(/\u0000/g, '').trim().slice(0, max) : '';

export function validateUrl(input: string): { ok: boolean; url: string; error?: string } {
  const trimmed = input.trim();
  if (!trimmed) return { ok: false, url: '', error: 'Renseignez une URL.' };
  if (trimmed.length > 2048) return { ok: false, url: '', error: 'URL trop longue (2048 caractères maximum).' };

  const withScheme = /^[a-zA-Z][a-zA-Z0-9+.-]*:/.test(trimmed) ? trimmed : `https://${trimmed}`;
  let parsed: URL;
  try {
    parsed = new URL(withScheme);
  } catch {
    return { ok: false, url: '', error: 'Format d’URL invalide.' };
  }

  if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') {
    return { ok: false, url: '', error: 'Seuls http:// et https:// sont autorisés.' };
  }
  if (!parsed.hostname || /[^a-z0-9.-]/i.test(parsed.hostname)) {
    return { ok: false, url: '', error: 'Nom de domaine invalide.' };
  }
  if (!parsed.hostname.includes('.') && parsed.hostname !== 'localhost') {
    return { ok: false, url: '', error: 'Nom de domaine incomplet (ex. youtube.com).' };
  }
  return { ok: true, url: parsed.toString() };
}

export function sanitizeAction(raw: unknown): ActionConfig | null {
  if (!isRecord(raw) || typeof raw.type !== 'string') return null;

  switch (raw.type) {
    case 'media': {
      const command = raw.command;
      if (command === 'playpause' || command === 'next' || command === 'previous') {
        return { type: 'media', command };
      }
      return null;
    }
    case 'volume': {
      const command = raw.command;
      if (command === 'up' || command === 'down' || command === 'mute') {
        return { type: 'volume', command };
      }
      return null;
    }
    case 'mic':
      return raw.command === 'toggle' ? { type: 'mic', command: 'toggle' } : null;
    case 'shortcut': {
      const chord = sanitizeChord(raw.chord);
      return chord ? { type: 'shortcut', chord } : null;
    }
    case 'app':
      return {
        type: 'app',
        path: cleanText(raw.path, 1024),
        args: cleanText(raw.args, 512),
      };
    case 'url':
      return { type: 'url', url: cleanText(raw.url, 2048) };
    default:
      return null;
  }
}

export function sanitizeIcon(raw: unknown): IconSpec | null {
  if (!isRecord(raw) || typeof raw.type !== 'string') return null;

  if (raw.type === 'library') {
    const name = cleanText(raw.name, 64);
    return /^[A-Za-z0-9]+$/.test(name) ? { type: 'library', name } : null;
  }
  if (raw.type === 'emoji') {
    const value = cleanText(raw.value, 16);
    return value ? { type: 'emoji', value } : null;
  }
  if (raw.type === 'image') {
    if (typeof raw.dataUrl !== 'string') return null;
    if (!raw.dataUrl.startsWith('data:image/') || raw.dataUrl.length > MAX_IMAGE_DATA_URL) return null;
    return { type: 'image', dataUrl: raw.dataUrl };
  }
  return null;
}

export function sanitizeColor(raw: unknown): string {
  return typeof raw === 'string' && /^#[0-9a-fA-F]{6}$/.test(raw) ? raw.toUpperCase() : DEFAULT_BUTTON_COLOR;
}

/** Indique si une carte contient encore quelque chose à effacer. */
export function isButtonConfigured(button: ButtonConfig, index: number): boolean {
  return (
    button.action !== null ||
    button.icon !== null ||
    button.notify === false ||
    button.disabled ||
    button.bgColor.toUpperCase() !== DEFAULT_BUTTON_COLOR ||
    button.label !== (DEFAULT_LABELS[index] ?? `Bouton ${index + 1}`)
  );
}

/** Remet une carte à zéro : plus d'action, plus d'icône, apparence par défaut. */
export function resetButtonPatch(index: number): Partial<ButtonConfig> {
  return {
    action: null,
    icon: null,
    label: DEFAULT_LABELS[index] ?? `Bouton ${index + 1}`,
    bgColor: DEFAULT_BUTTON_COLOR,
    disabled: false,
    notify: true,
  };
}

export function sanitizeButton(raw: unknown, index: number): ButtonConfig {
  const base = makeButton(index);
  if (!isRecord(raw)) return base;

  const id = typeof raw.id === 'string' && /^[A-Za-z0-9_-]{1,80}$/.test(raw.id) ? raw.id : base.id;
  const label = cleanText(raw.label, 40) || DEFAULT_LABELS[index] || `Bouton ${index + 1}`;

  return {
    id,
    label,
    icon: sanitizeIcon(raw.icon),
    bgColor: sanitizeColor(raw.bgColor),
    action: sanitizeAction(raw.action),
    disabled: raw.disabled === true,
    notify: raw.notify !== false,
  };
}

export function sanitizeProfile(raw: unknown, index: number): Profile {
  const now = new Date().toISOString();
  if (!isRecord(raw)) {
    const profile = makeDefaultConfig().profiles[0];
    return { ...profile, id: newId('profile'), name: index === 0 ? profile.name : `Profil ${index + 1}` };
  }

  const id = typeof raw.id === 'string' && /^[A-Za-z0-9_-]{1,80}$/.test(raw.id) ? raw.id : newId('profile');
  const name = cleanText(raw.name, 32) || `Profil ${index + 1}`;
  const rawButtons = Array.isArray(raw.buttons) ? raw.buttons : [];
  const buttons = Array.from({ length: 12 }, (_, i) => sanitizeButton(rawButtons[i], i));
  const createdAt = typeof raw.createdAt === 'string' && ISO_DATE.test(raw.createdAt) ? raw.createdAt : now;
  const updatedAt = typeof raw.updatedAt === 'string' && ISO_DATE.test(raw.updatedAt) ? raw.updatedAt : createdAt;

  return { id, name, buttons, createdAt, updatedAt };
}

export function sanitizeSettings(raw: unknown): AppSettings {
  if (!isRecord(raw)) return { ...DEFAULT_SETTINGS };
  const bool = (key: keyof AppSettings): boolean =>
    typeof raw[key] === 'boolean' ? (raw[key] as boolean) : DEFAULT_SETTINGS[key];
  return {
    launchAtLogin: bool('launchAtLogin'),
    startMinimized: bool('startMinimized'),
    closeToTray: bool('closeToTray'),
    showOsd: bool('showOsd'),
  };
}

export function sanitizeKeyMap(raw: unknown): string[] {
  const source = Array.isArray(raw) ? raw : [];
  const used = new Set<string>();
  const result: string[] = [];

  for (let i = 0; i < 12; i++) {
    const candidate = typeof source[i] === 'string' && HARDWARE_KEYS.includes(source[i]) ? (source[i] as string) : null;
    if (candidate && !used.has(candidate)) {
      used.add(candidate);
      result.push(candidate);
      continue;
    }
    const fallback = DEFAULT_KEY_MAP.find((key) => !used.has(key)) ?? DEFAULT_KEY_MAP[i];
    used.add(fallback);
    result.push(fallback);
  }
  return result;
}

export interface RepairResult {
  config: RootConfig;
  warnings: string[];
}

/**
 * Valide et répare une configuration non fiable (fichier abîmé, import externe).
 * Ne jette jamais : retourne toujours une configuration exploitable.
 */
export function repairConfig(raw: unknown): RepairResult {
  const warnings: string[] = [];
  const defaults = makeDefaultConfig();

  let source: unknown = raw;
  if (isRecord(raw) && isRecord(raw.config) && !Array.isArray(raw.profiles)) {
    source = raw.config;
  }

  if (!isRecord(source)) {
    return { config: defaults, warnings: ['Configuration illisible : valeurs par défaut restaurées.'] };
  }

  const rawProfiles = Array.isArray(source.profiles) ? source.profiles : [];
  const profiles: Profile[] = [];
  const ids = new Set<string>();

  rawProfiles.forEach((rawProfile, index) => {
    const profile = sanitizeProfile(rawProfile, index);
    if (ids.has(profile.id)) profile.id = newId('profile');
    ids.add(profile.id);
    profiles.push(profile);
  });

  if (!profiles.length) {
    warnings.push('Aucun profil valide : un profil par défaut a été créé.');
    defaults.profiles.forEach((profile) => profiles.push(profile));
  }

  const requestedActive = typeof source.activeProfileId === 'string' ? source.activeProfileId : '';
  const activeProfileId = profiles.some((profile) => profile.id === requestedActive)
    ? requestedActive
    : profiles[0].id;
  if (requestedActive && requestedActive !== activeProfileId) {
    warnings.push('Profil actif introuvable : retour au premier profil.');
  }

  const keyMap = sanitizeKeyMap(source.keyMap);
  if (!Array.isArray(source.keyMap) || source.keyMap.length !== 12) {
    warnings.push('Correspondances clavier incomplètes : valeurs par défaut complétées.');
  }

  return {
    config: {
      version: CONFIG_VERSION,
      activeProfileId,
      profiles,
      settings: sanitizeSettings(source.settings),
      keyMap,
    },
    warnings,
  };
}

export function isKnownKey(key: string): boolean {
  return KEY_NAMES.includes(key);
}

export function isValidModifier(value: unknown): boolean {
  return typeof value === 'string' && (MODIFIERS as string[]).includes(value);
}
