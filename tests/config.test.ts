import { describe, expect, it } from 'vitest';
import {
  isButtonConfigured,
  repairConfig,
  resetButtonPatch,
  sanitizeAction,
  sanitizeIcon,
  sanitizeKeyMap,
  validateUrl,
} from '../shared/config';
import { makeDefaultConfig, makeEmptyConfig, DEFAULT_KEY_MAP } from '../shared/defaults';

describe('validateUrl', () => {
  it('accepte un domaine nu et ajoute https', () => {
    const result = validateUrl('youtube.com');
    expect(result.ok).toBe(true);
    expect(result.url).toBe('https://youtube.com/');
  });

  it('accepte http et conserve le chemin', () => {
    const result = validateUrl('http://localhost:3000/app?x=1');
    expect(result.ok).toBe(true);
    expect(result.url).toContain('/app?x=1');
  });

  it('refuse les protocoles dangereux', () => {
    expect(validateUrl('javascript:alert(1)').ok).toBe(false);
    expect(validateUrl('file:///C:/secret.txt').ok).toBe(false);
    expect(validateUrl('ftp://example.com').ok).toBe(false);
  });

  it('refuse les saisies incomplètes', () => {
    expect(validateUrl('').ok).toBe(false);
    expect(validateUrl('pas un domaine').ok).toBe(false);
    expect(validateUrl('abc').ok).toBe(false);
  });
});

describe('sanitizeAction', () => {
  it('accepte les commandes média connues', () => {
    expect(sanitizeAction({ type: 'media', command: 'next' })).toEqual({ type: 'media', command: 'next' });
    expect(sanitizeAction({ type: 'media', command: 'stop' })).toBeNull();
  });

  it('normalise les raccourcis et rejette les touches inconnues', () => {
    expect(
      sanitizeAction({ type: 'shortcut', chord: { mods: ['shift', 'primary', 'shift'], key: 'C' } }),
    ).toEqual({ type: 'shortcut', chord: { mods: ['primary', 'shift'], key: 'C' } });
    expect(sanitizeAction({ type: 'shortcut', chord: { mods: ['primary'], key: 'NOPE' } })).toBeNull();
  });

  it('nettoie les actions application et URL', () => {
    expect(sanitizeAction({ type: 'app', path: '  C:/Tools/app.exe  ', args: ' --fast ' })).toEqual({
      type: 'app',
      path: 'C:/Tools/app.exe',
      args: '--fast',
    });
    expect(sanitizeAction({ type: 'url', url: ' https://example.com ' })).toEqual({
      type: 'url',
      url: 'https://example.com',
    });
  });

  it('rejette les types inconnus', () => {
    expect(sanitizeAction({ type: 'shell', command: 'rm -rf /' })).toBeNull();
    expect(sanitizeAction(null)).toBeNull();
  });
});

describe('sanitizeIcon', () => {
  it('accepte une icône de bibliothèque simple', () => {
    expect(sanitizeIcon({ type: 'library', name: 'Play' })).toEqual({ type: 'library', name: 'Play' });
    expect(sanitizeIcon({ type: 'library', name: '<script>' })).toBeNull();
  });

  it('accepte un emoji unique', () => {
    expect(sanitizeIcon({ type: 'emoji', value: '🎛️' })).toEqual({ type: 'emoji', value: '🎛️' });
    expect(sanitizeIcon({ type: 'emoji', value: '' })).toBeNull();
  });

  it('refuse les images non valides ou trop lourdes', () => {
    expect(sanitizeIcon({ type: 'image', dataUrl: 'data:image/png;base64,AAAA' })).not.toBeNull();
    expect(sanitizeIcon({ type: 'image', dataUrl: 'https://evil.test/x.png' })).toBeNull();
    const huge = `data:image/png;base64,${'A'.repeat(1_700_000)}`;
    expect(sanitizeIcon({ type: 'image', dataUrl: huge })).toBeNull();
  });
});

describe('sanitizeKeyMap', () => {
  it('produit 12 touches uniques', () => {
    const map = sanitizeKeyMap(['F13', 'F13', 'NOPE', 'F14']);
    expect(map).toHaveLength(12);
    expect(new Set(map).size).toBe(12);
    expect(map.every((key) => /^F(1[3-9]|2[0-4])$/.test(key))).toBe(true);
  });
});

describe('configuration initiale', () => {
  it('ne préremplit ni action ni icône', () => {
    for (const config of [makeDefaultConfig(), makeEmptyConfig()]) {
      expect(config.profiles[0].buttons).toHaveLength(12);
      expect(config.profiles[0].buttons.every((button) => button.action === null)).toBe(true);
      expect(config.profiles[0].buttons.every((button) => button.icon === null)).toBe(true);
    }
  });
});

describe('isButtonConfigured', () => {
  it('ne demande pas de confirmation pour une carte vierge', () => {
    const button = makeDefaultConfig().profiles[0].buttons[0];
    expect(isButtonConfigured(button, 0)).toBe(false);
  });

  it('détecte une action, une icône, un nom ou une préférence modifiés', () => {
    const base = makeDefaultConfig().profiles[0].buttons[0];
    expect(isButtonConfigured({ ...base, action: { type: 'media', command: 'next' } }, 0)).toBe(true);
    expect(isButtonConfigured({ ...base, icon: { type: 'emoji', value: '🔥' } }, 0)).toBe(true);
    expect(isButtonConfigured({ ...base, label: 'Musique' }, 0)).toBe(true);
    expect(isButtonConfigured({ ...base, notify: false }, 0)).toBe(true);
    expect(isButtonConfigured({ ...base, disabled: true }, 0)).toBe(true);
  });
});

describe('resetButtonPatch', () => {
  it('remet complètement une carte à zéro', () => {
    expect(resetButtonPatch(4)).toEqual({
      action: null,
      icon: null,
      label: 'Bouton 5',
      bgColor: '#262626',
      disabled: false,
      notify: true,
    });
  });
});

describe('repairConfig', () => {
  it('retourne une configuration par défaut pour une entrée illisible', () => {
    const { config, warnings } = repairConfig('nope');
    expect(config.profiles).toHaveLength(1);
    expect(config.profiles[0].buttons).toHaveLength(12);
    expect(config.keyMap).toEqual(DEFAULT_KEY_MAP);
    expect(warnings.length).toBeGreaterThan(0);
  });

  it('complète les boutons manquants et ignore les couleurs invalides', () => {
    const config = makeDefaultConfig();
    const raw = {
      ...config,
      profiles: [
        {
          ...config.profiles[0],
          buttons: [
            { id: 'btn-1', label: 'Mon bouton', bgColor: 'red', icon: { type: 'emoji', value: '🔥' }, action: { type: 'mic', command: 'toggle' }, disabled: true },
          ],
        },
      ],
    };

    const repaired = repairConfig(raw).config;
    const buttons = repaired.profiles[0].buttons;
    expect(buttons).toHaveLength(12);
    expect(buttons[0].label).toBe('Mon bouton');
    expect(buttons[0].bgColor).toMatch(/^#[0-9A-F]{6}$/);
    expect(buttons[0].disabled).toBe(true);
    expect(buttons[1].action).toBeNull();
  });

  it('corrige les identifiants de profil dupliqués et le profil actif inconnu', () => {
    const config = makeDefaultConfig();
    const profile = config.profiles[0];
    const raw = {
      ...config,
      activeProfileId: 'inexistant',
      profiles: [profile, { ...profile, name: 'Copie' }],
    };

    const repaired = repairConfig(raw).config;
    expect(repaired.profiles[0].id).not.toBe(repaired.profiles[1].id);
    expect(repaired.activeProfileId).toBe(repaired.profiles[0].id);
    expect(repaired.profiles).toHaveLength(2);
  });

  it('conserve les actions valides et supprime les actions corrompues', () => {
    const config = makeDefaultConfig();
    const raw = structuredClone(config);
    raw.profiles[0].buttons[0].action = { type: 'shortcut', chord: { mods: ['primary'], key: 'V' } };
    raw.profiles[0].buttons[1].action = { type: 'media', command: 'explode' } as never;

    const repaired = repairConfig(raw).config;
    expect(repaired.profiles[0].buttons[0].action).toEqual({
      type: 'shortcut',
      chord: { mods: ['primary'], key: 'V' },
    });
    expect(repaired.profiles[0].buttons[1].action).toBeNull();
  });

  it('termine toujours avec une version de schéma connue', () => {
    const config = repairConfig(makeDefaultConfig()).config;
    expect(config.version).toBe(1);
  });

  it('active les notifications par bouton par défaut et respecte leur désactivation', () => {
    const config = makeDefaultConfig();
    const raw = {
      ...config,
      profiles: [
        {
          ...config.profiles[0],
          buttons: [
            { id: 'btn-1', label: 'Sans notification', action: { type: 'media', command: 'next' }, notify: false },
            { id: 'btn-2', label: 'Avec notification', action: { type: 'media', command: 'next' } },
          ],
        },
      ],
    };

    const buttons = repairConfig(raw).config.profiles[0].buttons;
    expect(buttons[0].notify).toBe(false);
    expect(buttons[1].notify).toBe(true);
  });
});
