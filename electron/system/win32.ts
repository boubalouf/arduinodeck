import { spawn } from 'node:child_process';
import { existsSync } from 'node:fs';
import { shell } from 'electron';
import { MODIFIER_VK, WINDOWS_VK } from '../../shared/keys';
import type { AudioState, KeyChord, MediaCommand } from '../../shared/types';
import { splitArgs } from '../utils/args';
import type { SystemAdapter } from './types';
import { WinWorker } from './win-worker';

interface AudioReply {
  volume?: number;
  muted?: boolean;
  micMuted?: boolean | null;
}

function toAudio(reply: AudioReply): AudioState {
  return {
    volume: typeof reply.volume === 'number' ? Math.max(0, Math.min(100, Math.round(reply.volume))) : 0,
    muted: reply.muted === true,
    micMuted: typeof reply.micMuted === 'boolean' ? reply.micMuted : null,
  };
}

export class WindowsAdapter implements SystemAdapter {
  readonly platform = 'win32' as const;
  readonly label = 'Windows';
  private worker = new WinWorker();

  async media(command: MediaCommand): Promise<void> {
    await this.worker.request({ cmd: 'media', value: command });
  }

  async volumeUp(): Promise<AudioState> {
    return toAudio(await this.worker.request({ cmd: 'up', step: 5 }));
  }

  async volumeDown(): Promise<AudioState> {
    return toAudio(await this.worker.request({ cmd: 'down', step: 5 }));
  }

  async toggleMute(): Promise<AudioState> {
    return toAudio(await this.worker.request({ cmd: 'togglemute' }));
  }

  async toggleMic(): Promise<AudioState> {
    return toAudio(await this.worker.request({ cmd: 'togglemic' }));
  }

  async readAudio(): Promise<AudioState> {
    return toAudio(await this.worker.request({ cmd: 'state' }));
  }

  async sendShortcut(chord: KeyChord): Promise<void> {
    const vk = WINDOWS_VK[chord.key];
    if (vk === undefined) throw new Error(`Touche non prise en charge sous Windows : ${chord.key}`);
    const modifiers = [...new Set(chord.mods.map((modifier) => MODIFIER_VK[modifier]))];
    await this.worker.request({ cmd: 'key', mods: modifiers, vk });
  }

  async launchApp(appPath: string, args: string): Promise<void> {
    const trimmed = appPath.trim();
    if (!trimmed) throw new Error('Aucune application sélectionnée.');
    if (!existsSync(trimmed)) throw new Error(`Application introuvable : ${trimmed}`);

    if (trimmed.toLowerCase().endsWith('.lnk')) {
      const error = await shell.openPath(trimmed);
      if (error) throw new Error(`Lancement impossible : ${error}`);
      return;
    }

    await new Promise<void>((resolve, reject) => {
      const child = spawn(trimmed, splitArgs(args), {
        detached: true,
        stdio: 'ignore',
        windowsHide: false,
      });
      child.once('spawn', () => {
        child.unref();
        resolve();
      });
      child.once('error', (error) => reject(new Error(`Lancement impossible : ${error.message}`)));
    });
  }

  async openUrl(url: string): Promise<void> {
    await shell.openExternal(url);
  }

  async openPermissionSettings(): Promise<void> {
    // Windows ne requiert aucune autorisation pour l'écoute globale du clavier.
  }

  dispose(): void {
    this.worker.dispose();
  }
}
