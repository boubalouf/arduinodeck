import { describe, expect, it } from 'vitest';
import { createProfile, duplicateProfile, normalizeProfileName, uniqueProfileName } from '../shared/profiles';
import { makeProfile } from '../shared/defaults';
import { makeDefaultConfig } from '../shared/defaults';

describe('profils', () => {
  it('crée un profil avec 12 boutons', () => {
    const profile = createProfile('Travail', []);
    expect(profile.name).toBe('Travail');
    expect(profile.buttons).toHaveLength(12);
    expect(profile.id).toMatch(/^profile-/);
  });

  it('garantit des noms uniques', () => {
    const existing = [makeProfile('Musique'), makeProfile('Jeux')];
    expect(uniqueProfileName(existing, 'Musique')).toBe('Musique 2');
    expect(uniqueProfileName(existing, '  Nouveau   profil  ')).toBe('Nouveau profil');
  });

  it('nettoie et limite les noms', () => {
    expect(normalizeProfileName('  Jeu   vidéo  ')).toBe('Jeu vidéo');
    expect(normalizeProfileName('x'.repeat(80))).toHaveLength(32);
  });

  it('duplique un profil avec des identifiants distincts', () => {
    const source = makeDefaultConfig().profiles[0];
    source.buttons[0].action = { type: 'url', url: 'https://example.com' };
    const copy = duplicateProfile(source, [source]);
    expect(copy.buttons).toHaveLength(12);
    expect(copy.name).toBe(`${source.name} (copie)`);
    expect(copy.id).not.toBe(source.id);
    expect(copy.buttons[0].id).not.toBe(source.buttons[0].id);
    expect(copy.buttons[0].action).toEqual(source.buttons[0].action);
    expect(copy.buttons[0].action).not.toBe(source.buttons[0].action);
  });

  it('numérote les copies successives', () => {
    const source = makeProfile('Jeux');
    const first = duplicateProfile(source, [source]);
    const second = duplicateProfile(source, [source, first]);
    expect(first.name).toBe('Jeux (copie)');
    expect(second.name).toBe('Jeux (copie) 2');
  });
});
