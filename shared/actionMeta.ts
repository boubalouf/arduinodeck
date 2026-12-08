import type { ActionType, KeyChord, MediaCommand, VolumeCommand } from './types';

export interface ActionTypeMeta {
  type: ActionType;
  label: string;
  hint: string;
}

export const ACTION_TYPES: ActionTypeMeta[] = [
  { type: 'media', label: 'Lecture multimédia', hint: 'Play/Pause, piste suivante ou précédente' },
  { type: 'volume', label: 'Volume système', hint: 'Monter, baisser ou couper le son' },
  { type: 'mic', label: 'Microphone', hint: 'Activer ou couper le microphone' },
  { type: 'shortcut', label: 'Raccourci clavier', hint: 'Combinaison de touches adaptée à l’OS' },
  { type: 'app', label: 'Application', hint: 'Lancer un programme ou une application' },
  { type: 'url', label: 'Site web', hint: 'Ouvrir une adresse dans le navigateur' },
];

export const MEDIA_OPTIONS: { value: MediaCommand; label: string; icon: string }[] = [
  { value: 'playpause', label: 'Lecture / Pause', icon: 'Play' },
  { value: 'next', label: 'Piste suivante', icon: 'SkipForward' },
  { value: 'previous', label: 'Piste précédente', icon: 'SkipBack' },
];

export const VOLUME_OPTIONS: { value: VolumeCommand; label: string; icon: string }[] = [
  { value: 'up', label: 'Augmenter', icon: 'Volume2' },
  { value: 'down', label: 'Diminuer', icon: 'Volume1' },
  { value: 'mute', label: 'Couper / rétablir', icon: 'VolumeX' },
];

export const SHORTCUT_PRESETS: { label: string; chord: KeyChord }[] = [
  { label: 'Copier', chord: { mods: ['primary'], key: 'C' } },
  { label: 'Coller', chord: { mods: ['primary'], key: 'V' } },
  { label: 'Couper', chord: { mods: ['primary'], key: 'X' } },
  { label: 'Annuler', chord: { mods: ['primary'], key: 'Z' } },
  { label: 'Enregistrer', chord: { mods: ['primary'], key: 'S' } },
  { label: 'Alt + Tab', chord: { mods: ['alt'], key: 'Tab' } },
];

export const COLOR_PRESETS = [
  '#262626', '#1D2A33', '#1D3330', '#1D3327', '#2E2A1D', '#33241D', '#331D1D',
  '#2B1D33', '#1D2633', '#0E1A22', '#232323', '#121212',
];

export const MODIFIER_LABELS: Record<string, string> = {
  primary: '⌘ / Ctrl',
  ctrl: 'Ctrl',
  alt: 'Alt / ⌥',
  shift: 'Shift / ⇧',
};
