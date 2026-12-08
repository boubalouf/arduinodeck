import type { KeyChord, Modifier, PlatformId } from './types';

export const MODIFIERS: Modifier[] = ['primary', 'ctrl', 'alt', 'shift'];

const LETTERS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'.split('');
const DIGITS = '0123456789'.split('');
const FUNCTION_KEYS = Array.from({ length: 24 }, (_, i) => `F${i + 1}`);
const PUNCTUATION = ['-', '=', '[', ']', '\\', ';', "'", '`', ',', '.', '/'];
const NAVIGATION = [
  'Backspace',
  'Tab',
  'Enter',
  'Escape',
  'Space',
  'PageUp',
  'PageDown',
  'End',
  'Home',
  'Left',
  'Up',
  'Right',
  'Down',
  'Insert',
  'Delete',
];

/** Touches logiques utilisables dans un raccourci. */
export const KEY_NAMES: string[] = [...LETTERS, ...DIGITS, ...FUNCTION_KEYS, ...PUNCTUATION, ...NAVIGATION];

/** Touches acceptées pour le mapping matériel (ce que l'Arduino Micro envoie). */
export const HARDWARE_KEYS: string[] = FUNCTION_KEYS.slice(12);

export const WINDOWS_VK: Record<string, number> = (() => {
  const map: Record<string, number> = {};
  LETTERS.forEach((c, i) => (map[c] = 65 + i));
  DIGITS.forEach((d, i) => (map[d] = 48 + i));
  for (let i = 1; i <= 24; i++) map[`F${i}`] = 0x6f + i;
  Object.assign(map, {
    Backspace: 0x08,
    Tab: 0x09,
    Enter: 0x0d,
    Escape: 0x1b,
    Space: 0x20,
    PageUp: 0x21,
    PageDown: 0x22,
    End: 0x23,
    Home: 0x24,
    Left: 0x25,
    Up: 0x26,
    Right: 0x27,
    Down: 0x28,
    Insert: 0x2d,
    Delete: 0x2e,
    '-': 0xbd,
    '=': 0xbb,
    '[': 0xdb,
    ']': 0xdd,
    '\\': 0xdc,
    ';': 0xba,
    "'": 0xde,
    '`': 0xc0,
    ',': 0xbc,
    '.': 0xbe,
    '/': 0xbf,
  });
  return map;
})();

/** Codes clavier matériels macOS (ANSI). F21–F24 n'existent pas dans Carbon. */
export const MAC_KEYCODE: Record<string, number> = {
  A: 0, B: 11, C: 8, D: 2, E: 14, F: 3, G: 5, H: 4, I: 34, J: 38,
  K: 40, L: 37, M: 46, N: 45, O: 31, P: 35, Q: 12, R: 15, S: 1, T: 17,
  U: 32, V: 9, W: 13, X: 7, Y: 16, Z: 6,
  '0': 29, '1': 18, '2': 19, '3': 20, '4': 21, '5': 23, '6': 22,
  '7': 26, '8': 28, '9': 25,
  '-': 27, '=': 24, '[': 33, ']': 30, '\\': 42, ';': 41, "'": 39,
  '`': 50, ',': 43, '.': 47, '/': 44,
  Backspace: 51, Tab: 48, Enter: 36, Escape: 53, Space: 49,
  Left: 123, Right: 124, Down: 125, Up: 126,
  Home: 115, End: 119, PageUp: 116, PageDown: 121, Delete: 117, Insert: 114,
  F1: 122, F2: 120, F3: 99, F4: 118, F5: 96, F6: 97, F7: 98, F8: 100,
  F9: 101, F10: 109, F11: 103, F12: 111,
  F13: 105, F14: 107, F15: 113, F16: 106, F17: 64, F18: 79, F19: 80, F20: 90,
};

export const MODIFIER_VK: Record<Modifier, number> = {
  primary: 0x11,
  ctrl: 0x11,
  alt: 0x12,
  shift: 0x10,
};

export const MODIFIER_MAC: Record<Modifier, string> = {
  primary: 'command down',
  ctrl: 'control down',
  alt: 'option down',
  shift: 'shift down',
};

export const IS_PRINTABLE_KEY = (key: string): boolean =>
  (key.length === 1 && /[a-zA-Z0-9]/.test(key)) || ['-', '=', '[', ']', ';', "'", '`', ',', '.', '/', '\\', ' '].includes(key);

const MAC_KEY_LABELS: Record<string, string> = {
  Backspace: '⌫',
  Tab: '⇥',
  Enter: '↩',
  Escape: '⎋',
  Space: 'Espace',
  PageUp: '⇞',
  PageDown: '⇟',
  End: '↘',
  Home: '↖',
  Left: '←',
  Up: '↑',
  Right: '→',
  Down: '↓',
  Insert: '⌤',
  Delete: '⌦',
};

/** Libellé lisible et adapté à la plateforme. */
export function chordLabel(chord: KeyChord, platform: PlatformId | string): string {
  const isMac = platform === 'darwin';
  const key = isMac ? (MAC_KEY_LABELS[chord.key] ?? chord.key) : displayKey(chord.key);
  if (isMac) {
    const glyphs = chord.mods
      .map((m) => ({ primary: '⌘', ctrl: '⌃', alt: '⌥', shift: '⇧' })[m] ?? '')
      .join('');
    return `${glyphs}${key}`;
  }
  const mods = chord.mods.map((m) => ({ primary: 'Ctrl', ctrl: 'Ctrl', alt: 'Alt', shift: 'Shift' })[m] ?? '');
  return [...mods, key].filter(Boolean).join(' + ');
}

function displayKey(key: string): string {
  const arrows: Record<string, string> = { Up: '↑', Down: '↓', Left: '←', Right: '→' };
  return arrows[key] ?? key;
}

export function sanitizeChord(raw: unknown): KeyChord | null {
  if (!raw || typeof raw !== 'object') return null;
  const candidate = raw as { mods?: unknown; key?: unknown };
  if (typeof candidate.key !== 'string' || !KEY_NAMES.includes(candidate.key)) return null;
  const mods = Array.isArray(candidate.mods)
    ? MODIFIERS.filter((m) => (candidate.mods as unknown[]).includes(m))
    : [];
  return { mods, key: candidate.key };
}

export const DEFAULT_SHORTCUTS: KeyChord[] = [
  { mods: ['primary'], key: 'C' },
  { mods: ['primary'], key: 'V' },
  { mods: ['primary'], key: 'X' },
  { mods: ['primary'], key: 'S' },
  { mods: ['alt'], key: 'Tab' },
];
