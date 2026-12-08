import type { AudioState, KeyChord, MediaCommand, PlatformId } from '../../shared/types';

export interface SystemAdapter {
  readonly platform: PlatformId;
  readonly label: string;

  media(command: MediaCommand): Promise<void>;
  volumeUp(): Promise<AudioState>;
  volumeDown(): Promise<AudioState>;
  toggleMute(): Promise<AudioState>;
  toggleMic(): Promise<AudioState>;
  readAudio(): Promise<AudioState>;

  sendShortcut(chord: KeyChord): Promise<void>;
  launchApp(appPath: string, args: string): Promise<void>;
  openUrl(url: string): Promise<void>;
  openPermissionSettings(pane: 'accessibility' | 'input-monitoring'): Promise<void>;

  dispose(): void;
}
