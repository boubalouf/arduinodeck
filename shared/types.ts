export type PlatformId = 'win32' | 'darwin' | 'linux';

export type Modifier = 'primary' | 'ctrl' | 'alt' | 'shift';

/** Raccourci indépendant de l'OS : "primary" = Ctrl (Windows) / Cmd (macOS). */
export interface KeyChord {
  mods: Modifier[];
  key: string;
}

export type MediaCommand = 'playpause' | 'next' | 'previous';
export type VolumeCommand = 'up' | 'down' | 'mute';

export type ActionConfig =
  | { type: 'media'; command: MediaCommand }
  | { type: 'volume'; command: VolumeCommand }
  | { type: 'mic'; command: 'toggle' }
  | { type: 'shortcut'; chord: KeyChord }
  | { type: 'app'; path: string; args: string }
  | { type: 'url'; url: string };

export type ActionType = ActionConfig['type'];

export type IconSpec =
  | { type: 'library'; name: string }
  | { type: 'emoji'; value: string }
  | { type: 'image'; dataUrl: string };

export interface ButtonConfig {
  id: string;
  label: string;
  icon: IconSpec | null;
  bgColor: string;
  action: ActionConfig | null;
  disabled: boolean;
  /** Affiche l'OSD de confirmation quand l'action est déclenchée par ce bouton. */
  notify: boolean;
}

export interface Profile {
  id: string;
  name: string;
  buttons: ButtonConfig[];
  createdAt: string;
  updatedAt: string;
}

export interface AppSettings {
  launchAtLogin: boolean;
  startMinimized: boolean;
  closeToTray: boolean;
  showOsd: boolean;
}

export interface RootConfig {
  version: number;
  activeProfileId: string;
  profiles: Profile[];
  settings: AppSettings;
  /** 12 entrées : touche physique (F13–F24) associée à chaque bouton. */
  keyMap: string[];
}

export type PermissionState = 'granted' | 'denied' | 'not-required' | 'unknown';

export interface ListenerStatus {
  running: boolean;
  platform: PlatformId;
  permission: PermissionState;
  error: string | null;
}

export interface AudioState {
  volume: number;
  muted: boolean;
  micMuted: boolean | null;
}

export interface AppState {
  config: RootConfig;
  status: ListenerStatus;
  audio: AudioState | null;
  appVersion: string;
}

export interface ButtonFireEvent {
  profileId: string;
  buttonId: string;
  index: number;
  ok: boolean;
}

export interface HardwareKeyEvent {
  keycode: number;
  key: string | null;
  buttonIndex: number | null;
}

export interface OsdPayload {
  icon: string;
  title: string;
  subtitle?: string;
  tone?: 'default' | 'success' | 'error';
  progress?: number;
}

export interface ToastPayload {
  message: string;
  tone: 'info' | 'error';
}

export interface TestResult {
  ok: boolean;
  error?: string;
}

export interface InstalledApplication {
  path: string;
  name: string;
  /** Logo de l'application encodé en data URL PNG, ou null si indisponible. */
  icon: string | null;
}

export type ProfileAction =
  | { type: 'create'; name?: string }
  | { type: 'rename'; id: string; name: string }
  | { type: 'duplicate'; id: string }
  | { type: 'delete'; id: string }
  | { type: 'select'; id: string };

export interface ImportResult {
  ok: boolean;
  canceled?: boolean;
  path?: string;
  error?: string;
}

/** API exposée au renderer par le preload. */
export interface ArduinoDeckApi {
  getState(): Promise<AppState>;
  updateButton(buttonId: string, patch: Partial<ButtonConfig>): Promise<AppState>;
  moveButton(fromIndex: number, toIndex: number): Promise<AppState>;
  updateSettings(patch: Partial<AppSettings>): Promise<AppState>;
  setKeyMap(index: number, key: string): Promise<AppState>;
  profileAction(action: ProfileAction): Promise<AppState>;
  testAction(action: ActionConfig | null): Promise<TestResult>;
  setHardwareTest(enabled: boolean): Promise<void>;
  requestPermission(): Promise<ListenerStatus>;
  openPermissionSettings(pane: 'accessibility' | 'input-monitoring'): Promise<void>;
  exportConfig(): Promise<ImportResult>;
  importConfig(): Promise<ImportResult>;
  resetConfig(mode: 'defaults' | 'empty'): Promise<AppState>;
  listApplications(): Promise<InstalledApplication[]>;
  pickApplication(): Promise<InstalledApplication | null>;
  pickImage(): Promise<string | null>;
  minimizeWindow(): void;
  closeWindow(): void;
  quitApp(): void;
  openDataFolder(): Promise<void>;
  readAudioState(): Promise<AudioState | null>;
  onState(cb: (state: AppState) => void): () => void;
  onButtonFired(cb: (event: ButtonFireEvent) => void): () => void;
  onHardwareKey(cb: (event: HardwareKeyEvent) => void): () => void;
  onOsd(cb: (payload: OsdPayload) => void): () => void;
  onToast(cb: (payload: ToastPayload) => void): () => void;
  onAudio(cb: (audio: AudioState | null) => void): () => void;
}
