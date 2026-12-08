import { describe, expect, it } from 'vitest';
import { splitArgs } from '../electron/utils/args';

describe('splitArgs', () => {
  it('découpe les arguments simples', () => {
    expect(splitArgs('--profile=jeu -fullscreen')).toEqual(['--profile=jeu', '-fullscreen']);
  });

  it('respecte les guillemets et les espaces', () => {
    expect(splitArgs('--titre "Mon jeu" --dossier \'C:/Mes Documents\'')).toEqual([
      '--titre',
      'Mon jeu',
      '--dossier',
      'C:/Mes Documents',
    ]);
  });

  it('gère les guillemets échappés', () => {
    expect(splitArgs('--msg "Il a dit \\"bonjour\\""')).toEqual(['--msg', 'Il a dit "bonjour"']);
  });

  it('ignore les espaces superflus', () => {
    expect(splitArgs('   ')).toEqual([]);
    expect(splitArgs('  a   b  ')).toEqual(['a', 'b']);
  });
});
