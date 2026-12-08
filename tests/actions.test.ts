import { describe, expect, it, vi } from 'vitest';
import type { AudioState } from '../shared/types';
import { createActionRegistry } from '../electron/actions';
import type { ActionContext } from '../electron/actions/types';
import type { SystemAdapter } from '../electron/system/types';

function makeSystem(overrides: Partial<SystemAdapter> = {}): SystemAdapter {
  const base: SystemAdapter = {
    platform: 'win32',
    label: 'Test',
    media: vi.fn(async () => undefined),
    volumeUp: vi.fn(async () => ({ volume: 55, muted: false, micMuted: false }) as AudioState),
    volumeDown: vi.fn(async () => ({ volume: 45, muted: false, micMuted: false }) as AudioState),
    toggleMute: vi.fn(async () => ({ volume: 45, muted: true, micMuted: false }) as AudioState),
    toggleMic: vi.fn(async () => ({ volume: 45, muted: false, micMuted: true }) as AudioState),
    readAudio: vi.fn(async () => ({ volume: 45, muted: false, micMuted: false }) as AudioState),
    sendShortcut: vi.fn(async () => undefined),
    launchApp: vi.fn(async () => undefined),
    openUrl: vi.fn(async () => undefined),
    openPermissionSettings: vi.fn(async () => undefined),
    dispose: vi.fn(),
    ...overrides,
  };
  return base;
}

function makeContext(system: SystemAdapter): ActionContext {
  return { system, getAudio: () => null };
}

describe('registre d’actions', () => {
  it('exécute une commande média', async () => {
    const system = makeSystem();
    const result = await createActionRegistry().execute(
      { type: 'media', command: 'next' },
      makeContext(system),
    );
    expect(result.ok).toBe(true);
    expect(system.media).toHaveBeenCalledWith('next');
    expect(result.osd?.title).toBe('Piste suivante');
  });

  it('remonte le volume dans le retour visuel', async () => {
    const system = makeSystem();
    const result = await createActionRegistry().execute(
      { type: 'volume', command: 'up' },
      makeContext(system),
    );
    expect(result.ok).toBe(true);
    expect(result.audio?.volume).toBe(55);
    expect(result.osd?.progress).toBeCloseTo(0.55);
    expect(result.osd?.title).toContain('55');
  });

  it('signale l’état du micro après bascule', async () => {
    const system = makeSystem();
    const result = await createActionRegistry().execute(
      { type: 'mic', command: 'toggle' },
      makeContext(system),
    );
    expect(result.ok).toBe(true);
    expect(result.audio?.micMuted).toBe(true);
    expect(result.osd?.title).toBe('Microphone coupé');
  });

  it('envoie le raccourci et l’affiche adapté à la plateforme', async () => {
    const system = makeSystem({ platform: 'darwin', label: 'macOS' });
    const result = await createActionRegistry().execute(
      { type: 'shortcut', chord: { mods: ['primary'], key: 'C' } },
      makeContext(system),
    );
    expect(result.ok).toBe(true);
    expect(system.sendShortcut).toHaveBeenCalledWith({ mods: ['primary'], key: 'C' });
    expect(result.osd?.title).toBe('⌘C');
  });

  it('refuse une URL invalide sans ouvrir le navigateur', async () => {
    const system = makeSystem();
    const result = await createActionRegistry().execute(
      { type: 'url', url: 'javascript:alert(1)' },
      makeContext(system),
    );
    expect(result.ok).toBe(false);
    expect(system.openUrl).not.toHaveBeenCalled();
  });

  it('normalise l’URL valide avant ouverture', async () => {
    const system = makeSystem();
    const result = await createActionRegistry().execute(
      { type: 'url', url: 'youtube.com' },
      makeContext(system),
    );
    expect(result.ok).toBe(true);
    expect(system.openUrl).toHaveBeenCalledWith('https://youtube.com/');
  });

  it('propage proprement une erreur système', async () => {
    const system = makeSystem({
      launchApp: vi.fn(async () => {
        throw new Error('Application introuvable');
      }),
    });
    const result = await createActionRegistry().execute(
      { type: 'app', path: 'C:/absent.exe', args: '' },
      makeContext(system),
    );
    expect(result.ok).toBe(false);
    expect(result.error).toContain('introuvable');
  });

  it('échoue proprement sur un type inconnu', async () => {
    const result = await createActionRegistry().execute(
      { type: 'shell', command: 'x' } as never,
      makeContext(makeSystem()),
    );
    expect(result.ok).toBe(false);
    expect(result.error).toContain('inconnu');
  });
});
