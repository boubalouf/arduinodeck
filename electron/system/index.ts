import type { AudioState, KeyChord } from '../../shared/types';
import { MacAdapter } from './darwin';
import type { SystemAdapter } from './types';
import { WindowsAdapter } from './win32';

class UnsupportedAdapter implements SystemAdapter {
  readonly platform = 'linux' as const;
  readonly label = 'Système non pris en charge';

  private fail(): never {
    throw new Error('Le contrôle système n’est pris en charge que sous Windows et macOS.');
  }

  async media(): Promise<void> {
    this.fail();
  }
  async volumeUp(): Promise<AudioState> {
    this.fail();
  }
  async volumeDown(): Promise<AudioState> {
    this.fail();
  }
  async toggleMute(): Promise<AudioState> {
    this.fail();
  }
  async toggleMic(): Promise<AudioState> {
    this.fail();
  }
  async readAudio(): Promise<AudioState> {
    return { volume: 0, muted: false, micMuted: null };
  }
  async sendShortcut(_chord: KeyChord): Promise<void> {
    this.fail();
  }
  async launchApp(): Promise<void> {
    this.fail();
  }
  async openUrl(): Promise<void> {
    this.fail();
  }
  async openPermissionSettings(): Promise<void> {
    this.fail();
  }
  dispose(): void {
    /* rien */
  }
}

export function createSystemAdapter(): SystemAdapter {
  if (process.platform === 'win32') return new WindowsAdapter();
  if (process.platform === 'darwin') return new MacAdapter();
  return new UnsupportedAdapter();
}
