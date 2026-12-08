import { describe, expect, it } from 'vitest';
import { chordLabel, MAC_KEYCODE, WINDOWS_VK } from '../shared/keys';

describe('mappings clavier', () => {
  it('associe correctement F13 à F24 sous Windows', () => {
    expect(WINDOWS_VK.F13).toBe(0x7c);
    expect(WINDOWS_VK.F24).toBe(0x87);
  });

  it('associe F13 à F20 sous macOS', () => {
    expect(MAC_KEYCODE.F13).toBe(105);
    expect(MAC_KEYCODE.F20).toBe(90);
    expect(MAC_KEYCODE.F21).toBeUndefined();
  });
});

describe('chordLabel', () => {
  it('affiche les modificateurs Windows', () => {
    expect(chordLabel({ mods: ['primary'], key: 'C' }, 'win32')).toBe('Ctrl + C');
    expect(chordLabel({ mods: ['primary', 'shift'], key: 'S' }, 'win32')).toBe('Ctrl + Shift + S');
  });

  it('affiche les glyphes macOS', () => {
    expect(chordLabel({ mods: ['primary'], key: 'C' }, 'darwin')).toBe('⌘C');
    expect(chordLabel({ mods: ['primary', 'shift'], key: 'S' }, 'darwin')).toBe('⌘⇧S');
    expect(chordLabel({ mods: ['alt'], key: 'Tab' }, 'darwin')).toBe('⌥⇥');
  });

  it('adapte les flèches', () => {
    expect(chordLabel({ mods: [], key: 'Up' }, 'darwin')).toBe('↑');
    expect(chordLabel({ mods: ['primary'], key: 'Up' }, 'win32')).toBe('Ctrl + ↑');
  });
});
