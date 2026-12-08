import { execFile, spawn } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { promisify } from 'node:util';
import { app, shell } from 'electron';
import { IS_PRINTABLE_KEY, MAC_KEYCODE, MODIFIER_MAC } from '../../shared/keys';
import type { AudioState, KeyChord, MediaCommand } from '../../shared/types';
import { log } from '../logger';
import { splitArgs } from '../utils/args';
import type { SystemAdapter } from './types';

const exec = promisify(execFile);

const clamp = (value: number): number => Math.max(0, Math.min(100, Math.round(value)));

export class MacAdapter implements SystemAdapter {
  readonly platform = 'darwin' as const;
  readonly label = 'macOS';

  private get helperPath(): string {
    return app.isPackaged
      ? path.join(process.resourcesPath, 'bin', 'mediakey')
      : path.join(app.getAppPath(), 'native', 'macos', 'bin', 'mediakey');
  }

  private async osa(lines: string[]): Promise<string> {
    const args = lines.flatMap((line) => ['-e', line]);
    const { stdout } = await exec('/usr/bin/osascript', args, { timeout: 12_000 });
    return stdout.trim();
  }

  private parseAudio(raw: string): AudioState {
    const [volume, muted, input] = raw.split('|').map((part) => part.trim());
    const inputVolume = /^\d+$/.test(input ?? '') ? Number(input) : null;
    return {
      volume: clamp(Number(volume) || 0),
      muted: muted === 'true',
      micMuted: inputVolume === null ? null : inputVolume === 0,
    };
  }

  private async readStateScript(prefix: string[] = []): Promise<AudioState> {
    const raw = await this.osa([
      'set v to get volume settings',
      ...prefix,
      'set v2 to get volume settings',
      'return ((output volume of v2) as string) & "|" & ((output muted of v2) as string) & "|" & ((input volume of v2) as string)',
    ]);
    return this.parseAudio(raw);
  }

  async media(command: MediaCommand): Promise<void> {
    if (fs.existsSync(this.helperPath)) {
      try {
        await exec(this.helperPath, [command], { timeout: 5000 });
        return;
      } catch (error) {
        log.warn('Helper multimédia en échec, repli AppleScript', error);
      }
    }
    await this.mediaFallback(command);
  }

  /** Repli quand le helper Swift n'est pas compilé (build depuis les sources). */
  private async mediaFallback(command: MediaCommand): Promise<void> {
    const verbs: Record<MediaCommand, string> = {
      playpause: 'playpause',
      next: 'next track',
      previous: 'previous track',
    };
    for (const target of ['Music', 'Spotify']) {
      try {
        await this.osa([`tell application "${target}" to ${verbs[command]}`]);
        return;
      } catch {
        /* application absente ou non pilotable */
      }
    }
    throw new Error(
      'Contrôle multimédia indisponible. Compilez le helper macOS (npm run build:mac-helper) puis relancez ArduinoDeck.',
    );
  }

  async volumeUp(): Promise<AudioState> {
    return this.readStateScript([
      'set target to (output volume of v) + 6',
      'if target > 100 then set target to 100',
      'set volume output volume target',
    ]);
  }

  async volumeDown(): Promise<AudioState> {
    return this.readStateScript([
      'set target to (output volume of v) - 6',
      'if target < 0 then set target to 0',
      'set volume output volume target',
    ]);
  }

  async toggleMute(): Promise<AudioState> {
    return this.readStateScript([
      'set currentMuted to output muted of v',
      'set volume output muted (not currentMuted)',
    ]);
  }

  async toggleMic(): Promise<AudioState> {
    const raw = await this.osa([
      'set v to get volume settings',
      'set current to input volume of v',
      'if current is 0 then',
      'set volume input volume 80',
      'else',
      'set volume input volume 0',
      'end if',
      'set v2 to get volume settings',
      'return ((output volume of v2) as string) & "|" & ((output muted of v2) as string) & "|" & ((input volume of v2) as string)',
    ]).catch((error: Error) => {
      throw new Error(
        `Le microphone sélectionné ne permet pas le contrôle du volume d’entrée (${error.message.split('\n')[0]}).`,
      );
    });
    return this.parseAudio(raw);
  }

  async readAudio(): Promise<AudioState> {
    try {
      return await this.readStateScript();
    } catch {
      return { volume: 0, muted: false, micMuted: null };
    }
  }

  async sendShortcut(chord: KeyChord): Promise<void> {
    const code = MAC_KEYCODE[chord.key];
    const modifiers = chord.mods.map((modifier) => MODIFIER_MAC[modifier]);
    const using = modifiers.length ? ` using {${modifiers.join(', ')}}` : '';
    const escaped = chord.key.toLowerCase().replace(/\\/g, '\\\\').replace(/"/g, '\\"');

    let script: string;
    if (IS_PRINTABLE_KEY(chord.key) && code !== undefined) {
      script = `tell application "System Events" to keystroke "${escaped}"${using}`;
    } else if (code !== undefined) {
      script = `tell application "System Events" to key code ${code}${using}`;
    } else {
      throw new Error(
        `La touche ${chord.key} n’est pas programmable sous macOS avec l’API System Events.`,
      );
    }

    try {
      await this.osa([script]);
    } catch (error) {
      throw new Error(
        `Raccourci refusé par macOS. Autorisez ArduinoDeck dans Réglages Système › Confidentialité et sécurité › Accessibilité. (${(error as Error).message.split('\n')[0]})`,
      );
    }
  }

  async launchApp(appPath: string, args: string): Promise<void> {
    const trimmed = appPath.trim();
    if (!trimmed) throw new Error('Aucune application sélectionnée.');
    if (!fs.existsSync(trimmed)) throw new Error(`Application introuvable : ${trimmed}`);

    const isBundle = trimmed.endsWith('.app') || fs.statSync(trimmed).isDirectory();
    const extraArgs = splitArgs(args);

    if (isBundle) {
      const openArgs = ['-a', trimmed];
      if (extraArgs.length) openArgs.push('--args', ...extraArgs);
      await exec('/usr/bin/open', openArgs, { timeout: 10_000 });
      return;
    }

    await new Promise<void>((resolve, reject) => {
      const child = spawn(trimmed, extraArgs, { detached: true, stdio: 'ignore' });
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

  async openPermissionSettings(pane: 'accessibility' | 'input-monitoring'): Promise<void> {
    const anchor = pane === 'input-monitoring' ? 'Privacy_ListenEvent' : 'Privacy_Accessibility';
    await shell.openExternal(`x-apple.systempreferences:com.apple.preference.security?${anchor}`);
  }

  dispose(): void {
    /* aucun processus persistant */
  }
}
