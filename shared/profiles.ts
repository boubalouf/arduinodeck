import type { ButtonConfig, Profile } from './types';
import { makeButton, makeProfile } from './defaults';

export function newId(prefix: string): string {
  const cryptoApi = globalThis.crypto;
  if (cryptoApi && typeof cryptoApi.randomUUID === 'function') {
    return `${prefix}-${cryptoApi.randomUUID()}`;
  }
  return `${prefix}-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
}

export function normalizeProfileName(raw: string): string {
  return raw.replace(/\s+/g, ' ').trim().slice(0, 32);
}

export function uniqueProfileName(existing: Profile[], desired: string): string {
  const base = normalizeProfileName(desired) || 'Nouveau profil';
  const names = new Set(existing.map((p) => p.name.toLowerCase()));
  if (!names.has(base.toLowerCase())) return base;
  for (let i = 2; i < 100; i++) {
    const candidate = `${base} ${i}`.slice(0, 32);
    if (!names.has(candidate.toLowerCase())) return candidate;
  }
  return `${base} ${Date.now().toString(36)}`.slice(0, 32);
}

export function createProfile(name: string, existing: Profile[]): Profile {
  return makeProfile(uniqueProfileName(existing, name));
}

export function duplicateProfile(source: Profile, existing: Profile[]): Profile {
  const now = new Date().toISOString();
  return {
    id: newId('profile'),
    name: uniqueProfileName(existing, `${source.name} (copie)`),
    createdAt: now,
    updatedAt: now,
    buttons: source.buttons.map((button, index) => ({
      ...cloneButton(button),
      id: `${newId('btn')}-${index}`,
    })),
  };
}

export function cloneButton(button: ButtonConfig): ButtonConfig {
  return {
    ...button,
    icon: button.icon ? { ...button.icon } : null,
    action: button.action ? (structuredCloneSafe(button.action)) : null,
  };
}

function structuredCloneSafe<T>(value: T): T {
  return JSON.parse(JSON.stringify(value)) as T;
}

export function reindexButtons(buttons: ButtonConfig[]): ButtonConfig[] {
  return buttons.map((button, index) => makeButton(index, button));
}
