import type { ActionConfig } from '../../shared/types';

export const ACTION_DRAG_TYPE = 'application/x-arduinodeck-action';

export interface ActionTemplate {
  id: string;
  group: string;
  label: string;
  hint: string;
  icon: string;
  bgColor?: string;
  action: ActionConfig;
}

/**
 * Catalogue de la bibliothèque d'actions. Les actions « Application » et
 * « Site web » n'embarquent volontairement aucun paramètre : ils sont saisis
 * après le dépôt sur une carte.
 */
export const ACTION_LIBRARY: ActionTemplate[] = [
  {
    id: 'media-playpause',
    group: 'Média',
    label: 'Lecture / Pause',
    hint: 'Commande média du système',
    icon: 'Play',
    bgColor: '#1D2A33',
    action: { type: 'media', command: 'playpause' },
  },
  {
    id: 'media-next',
    group: 'Média',
    label: 'Piste suivante',
    hint: 'Commande média du système',
    icon: 'SkipForward',
    action: { type: 'media', command: 'next' },
  },
  {
    id: 'media-previous',
    group: 'Média',
    label: 'Piste précédente',
    hint: 'Commande média du système',
    icon: 'SkipBack',
    action: { type: 'media', command: 'previous' },
  },
  {
    id: 'volume-up',
    group: 'Volume',
    label: 'Volume +',
    hint: 'Monte le son de 5 %',
    icon: 'Volume2',
    action: { type: 'volume', command: 'up' },
  },
  {
    id: 'volume-down',
    group: 'Volume',
    label: 'Volume -',
    hint: 'Baisse le son de 5 %',
    icon: 'Volume1',
    action: { type: 'volume', command: 'down' },
  },
  {
    id: 'volume-mute',
    group: 'Volume',
    label: 'Couper / rétablir',
    hint: 'Bascule le son du système',
    icon: 'VolumeX',
    action: { type: 'volume', command: 'mute' },
  },
  {
    id: 'mic-toggle',
    group: 'Microphone',
    label: 'Micro on/off',
    hint: 'Bascule le microphone par défaut',
    icon: 'Mic',
    bgColor: '#1D3327',
    action: { type: 'mic', command: 'toggle' },
  },
  {
    id: 'shortcut-copy',
    group: 'Raccourcis',
    label: 'Copier',
    hint: 'Ctrl/Cmd + C',
    icon: 'Copy',
    action: { type: 'shortcut', chord: { mods: ['primary'], key: 'C' } },
  },
  {
    id: 'shortcut-paste',
    group: 'Raccourcis',
    label: 'Coller',
    hint: 'Ctrl/Cmd + V',
    icon: 'Copy',
    action: { type: 'shortcut', chord: { mods: ['primary'], key: 'V' } },
  },
  {
    id: 'shortcut-cut',
    group: 'Raccourcis',
    label: 'Couper',
    hint: 'Ctrl/Cmd + X',
    icon: 'Scissors',
    action: { type: 'shortcut', chord: { mods: ['primary'], key: 'X' } },
  },
  {
    id: 'shortcut-undo',
    group: 'Raccourcis',
    label: 'Annuler',
    hint: 'Ctrl/Cmd + Z',
    icon: 'Undo2',
    action: { type: 'shortcut', chord: { mods: ['primary'], key: 'Z' } },
  },
  {
    id: 'shortcut-save',
    group: 'Raccourcis',
    label: 'Enregistrer',
    hint: 'Ctrl/Cmd + S',
    icon: 'Save',
    action: { type: 'shortcut', chord: { mods: ['primary'], key: 'S' } },
  },
  {
    id: 'shortcut-alt-tab',
    group: 'Raccourcis',
    label: 'Changer de fenêtre',
    hint: 'Alt + Tab',
    icon: 'Keyboard',
    action: { type: 'shortcut', chord: { mods: ['alt'], key: 'Tab' } },
  },
  {
    id: 'app-launch',
    group: 'Applications et sites',
    label: 'Application',
    hint: 'Choisir le programme après le dépôt',
    icon: 'AppWindow',
    action: { type: 'app', path: '', args: '' },
  },
  {
    id: 'url-open',
    group: 'Applications et sites',
    label: 'Site web',
    hint: 'Saisir l’adresse après le dépôt',
    icon: 'Globe',
    action: { type: 'url', url: '' },
  },
];

export function findActionTemplate(id: string): ActionTemplate | null {
  return ACTION_LIBRARY.find((template) => template.id === id) ?? null;
}
