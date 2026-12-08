import {
  app,
  dialog,
  Menu,
  nativeImage,
  shell,
  systemPreferences,
  Tray,
  type BrowserWindow,
  type MenuItemConstructorOptions,
  type OpenDialogOptions,
} from 'electron';
import fs from 'node:fs';
import path from 'node:path';
import { sanitizeAction, sanitizeButton, sanitizeSettings } from '../shared/config';
import { makeDefaultConfig, makeEmptyConfig } from '../shared/defaults';
import { HARDWARE_KEYS } from '../shared/keys';
import { createProfile, duplicateProfile, normalizeProfileName } from '../shared/profiles';
import type {
  ActionConfig,
  AppSettings,
  AudioState,
  ButtonConfig,
  ButtonFireEvent,
  HardwareKeyEvent,
  ImportResult,
  InstalledApplication,
  ListenerStatus,
  PlatformId,
  Profile,
  ProfileAction,
  RootConfig,
  TestResult,
  ToastPayload,
} from '../shared/types';
import { createActionRegistry } from './actions';
import { describeApplication, listInstalledApplications } from './applications';
import type { ActionRegistry } from './actions/registry';
import { applyLoginItemSettings } from './autostart';
import { log } from './logger';
import { OsdManager } from './osd';
import { KeyboardListener } from './shortcuts/listener';
import { ConfigStore } from './store/config-store';
import { createSystemAdapter } from './system';
import type { SystemAdapter } from './system/types';
import { resourcePath } from './utils/paths';
import { createMainWindow, createOsdWindow } from './windows';

const TINY_PNG =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+ip1sAAAAASUVORK5CYII=';

export class AppRuntime {
  readonly store = new ConfigStore();
  readonly system: SystemAdapter = createSystemAdapter();
  readonly registry: ActionRegistry = createActionRegistry();
  readonly osd: OsdManager;

  private readonly listener: KeyboardListener;
  private mainWindow: BrowserWindow | null = null;
  private tray: Tray | null = null;
  private status: ListenerStatus;
  private audio: AudioState | null = null;
  private hardwareTest = false;
  private heldKeys = new Set<number>();
  private audioTimer: NodeJS.Timeout | null = null;
  private audioBusy = false;
  private quitting = false;
  private disposed = false;

  constructor() {
    this.osd = new OsdManager(() => this.store.get().settings, createOsdWindow);
    this.listener = new KeyboardListener(
      (keycode, keyName) => this.onKeyDown(keycode, keyName),
      (keycode) => this.heldKeys.delete(keycode),
    );
    this.status = {
      running: false,
      platform: process.platform as PlatformId,
      permission: 'unknown',
      error: null,
    };
    this.store.onChange(() => {
      this.updateTrayMenu();
      this.broadcastState();
    });
  }

  start(): void {
    this.refreshPermission();

    const started = this.listener.start();
    this.status.running = started.ok;
    this.status.error = started.error ?? null;

    this.createTray();
    this.updateTrayMenu();
    applyLoginItemSettings(this.store.get().settings);

    const settings = this.store.get().settings;
    const hidden = process.argv.includes('--hidden') || settings.startMinimized;
    if (hidden) this.hideToBackground();
    else this.showMainWindow();

    void this.refreshAudio();
    this.audioTimer = setInterval(() => {
      if (!this.disposed && this.mainWindow?.isVisible()) void this.refreshAudio();
    }, 5000);

    log.info('ArduinoDeck démarré', {
      platform: process.platform,
      version: app.getVersion(),
      listener: this.status.running,
    });
  }

  shutdown(): void {
    if (this.disposed) return;
    this.disposed = true;
    this.quitting = true;
    if (this.audioTimer) clearInterval(this.audioTimer);
    this.audioTimer = null;
    this.listener.stop();
    this.system.dispose();
    this.osd.destroy();
    this.tray?.destroy();
    this.tray = null;
    this.store.flush();
  }

  quit(): void {
    this.quitting = true;
    this.store.flush();
    app.quit();
  }

  // ---------------------------------------------------------------------------
  // Fenêtres
  // ---------------------------------------------------------------------------

  showMainWindow(): void {
    if (this.disposed) return;

    if (!this.mainWindow || this.mainWindow.isDestroyed()) {
      const win = createMainWindow();
      this.mainWindow = win;

      win.on('close', (event) => {
        if (this.quitting) return;
        event.preventDefault();
        if (this.store.get().settings.closeToTray) {
          win.hide();
        } else {
          win.destroy();
          this.mainWindow = null;
        }
        if (process.platform === 'darwin') app.dock?.hide();
      });

      win.on('closed', () => {
        if (this.mainWindow === win) this.mainWindow = null;
      });

      win.on('focus', () => this.refreshPermission());
      win.webContents.on('did-finish-load', () => this.broadcastState());
    }

    const win = this.mainWindow;
    if (!win) return;
    if (win.isMinimized()) win.restore();
    win.show();
    win.focus();
    if (process.platform === 'darwin') app.dock?.show();
  }

  hideToBackground(): void {
    if (this.mainWindow && !this.mainWindow.isDestroyed()) this.mainWindow.hide();
    if (process.platform === 'darwin') app.dock?.hide();
  }

  minimizeWindow(): void {
    this.mainWindow?.minimize();
  }

  closeWindow(): void {
    this.mainWindow?.close();
  }

  // ---------------------------------------------------------------------------
  // État et notifications
  // ---------------------------------------------------------------------------

  getState() {
    return {
      config: structuredClone(this.store.get()),
      status: { ...this.status },
      audio: this.audio,
      appVersion: app.getVersion(),
    };
  }

  private sendToMain(channel: string, payload: unknown): void {
    const win = this.mainWindow;
    if (!win || win.isDestroyed() || win.webContents.isDestroyed()) return;
    win.webContents.send(channel, payload);
  }

  broadcastState(): void {
    this.sendToMain('state:changed', this.getState());
  }

  private pushToast(payload: ToastPayload): void {
    this.sendToMain('toast:show', payload);
  }

  private activeProfile(): Profile {
    const config = this.store.get();
    return config.profiles.find((profile) => profile.id === config.activeProfileId) ?? config.profiles[0];
  }

  // ---------------------------------------------------------------------------
  // Clavier
  // ---------------------------------------------------------------------------

  private refreshPermission(): void {
    const previous = this.status.permission;
    if (process.platform !== 'darwin') {
      this.status.permission = 'not-required';
      return;
    }
    try {
      this.status.permission = systemPreferences.isTrustedAccessibilityClient(false)
        ? 'granted'
        : 'denied';
    } catch {
      this.status.permission = 'unknown';
    }
    if (previous !== this.status.permission) this.broadcastState();
  }

  requestPermission(): ListenerStatus {
    if (process.platform === 'darwin') {
      try {
        systemPreferences.isTrustedAccessibilityClient(true);
      } catch (error) {
        log.warn('Demande d’autorisation macOS impossible', error);
      }
    }
    this.refreshPermission();

    if (!this.listener.running) {
      const started = this.listener.start();
      this.status.running = started.ok;
      this.status.error = started.error ?? null;
    }
    this.updateTrayMenu();
    this.broadcastState();
    return { ...this.status };
  }

  async openPermissionSettings(pane: 'accessibility' | 'input-monitoring'): Promise<void> {
    try {
      await this.system.openPermissionSettings(pane);
    } catch (error) {
      log.warn('Ouverture des réglages système impossible', error);
    }
  }

  private onKeyDown(keycode: number, keyName: string | null): void {
    if (this.disposed) return;
    if (this.heldKeys.has(keycode)) return;
    this.heldKeys.add(keycode);

    const config = this.store.get();
    const index = keyName ? config.keyMap.indexOf(keyName) : -1;

    if (this.hardwareTest) {
      const payload: HardwareKeyEvent = { keycode, key: keyName, buttonIndex: index >= 0 ? index : null };
      this.sendToMain('hardware:key', payload);
      return;
    }

    if (index < 0) return;
    const profile = this.activeProfile();
    const button = profile.buttons[index];
    if (!button || button.disabled || !button.action) return;

    void this.executeAction(
      button.action,
      {
        profileId: profile.id,
        buttonId: button.id,
        index,
      },
      { notify: button.notify },
    );
  }

  setHardwareTest(enabled: boolean): void {
    this.hardwareTest = enabled;
    log.info(`Mode test matériel ${enabled ? 'activé' : 'désactivé'}`);
  }

  // ---------------------------------------------------------------------------
  // Actions
  // ---------------------------------------------------------------------------

  async executeAction(
    action: ActionConfig,
    trigger?: { profileId: string; buttonId: string; index: number },
    options: { notify?: boolean } = {},
  ): Promise<TestResult> {
    const result = await this.registry.execute(action, {
      system: this.system,
      getAudio: () => this.audio,
    });

    if (result.audio) {
      this.audio = result.audio;
      this.sendToMain('audio:state', result.audio);
    }

    if (result.ok) {
      log.info(`Action exécutée : ${action.type}`, trigger);
      const notify = options.notify !== false;
      if (result.osd && notify) this.osd.show(result.osd);
    } else {
      log.error(`Action impossible : ${action.type}`, result.error);
      this.osd.show({
        icon: '⚠️',
        title: 'Action impossible',
        subtitle: result.error,
        tone: 'error',
      });
      this.pushToast({ message: result.error ?? 'Erreur inconnue', tone: 'error' });
    }

    if (trigger) {
      const fired: ButtonFireEvent = { ...trigger, ok: result.ok };
      this.sendToMain('button:fired', fired);
    }

    return { ok: result.ok, error: result.error };
  }

  async testAction(raw: unknown): Promise<TestResult> {
    const action = sanitizeAction(raw);
    if (!action) return { ok: false, error: 'Action incomplète ou invalide.' };
    return this.executeAction(action);
  }

  // ---------------------------------------------------------------------------
  // Audio
  // ---------------------------------------------------------------------------

  async refreshAudio(): Promise<AudioState | null> {
    if (this.audioBusy || this.disposed) return this.audio;
    this.audioBusy = true;
    try {
      const audio = await this.system.readAudio();
      this.audio = audio;
      this.sendToMain('audio:state', audio);
      return audio;
    } catch (error) {
      log.warn('État audio indisponible', error);
      return this.audio;
    } finally {
      this.audioBusy = false;
    }
  }

  readAudioNow(): Promise<AudioState | null> {
    return this.refreshAudio();
  }

  // ---------------------------------------------------------------------------
  // Configuration
  // ---------------------------------------------------------------------------

  updateButton(buttonId: string, patch: Partial<ButtonConfig>): void {
    const profile = this.activeProfile();
    if (!profile) return;
    const index = profile.buttons.findIndex((button) => button.id === buttonId);
    if (index < 0) return;

    this.store.update((draft) => {
      const target = draft.profiles.find((item) => item.id === profile.id);
      if (!target) return;
      const current = target.buttons[index];
      target.buttons[index] = sanitizeButton(
        { ...current, ...patch, id: current.id },
        index,
      );
      target.updatedAt = new Date().toISOString();
    });
  }

  moveButton(fromIndex: number, toIndex: number): void {
    if (!Number.isInteger(fromIndex) || !Number.isInteger(toIndex)) return;
    if (fromIndex === toIndex || fromIndex < 0 || toIndex < 0 || fromIndex > 11 || toIndex > 11) return;

    this.store.update((draft) => {
      const target = draft.profiles.find((profile) => profile.id === draft.activeProfileId);
      if (!target) return;
      const [moved] = target.buttons.splice(fromIndex, 1);
      target.buttons.splice(toIndex, 0, moved);
      target.updatedAt = new Date().toISOString();
    });
  }

  updateSettings(patch: Partial<AppSettings>): void {
    const current = this.store.get().settings;
    const next = sanitizeSettings({ ...current, ...patch });
    this.store.update((draft) => {
      draft.settings = next;
    });

    if (next.launchAtLogin !== current.launchAtLogin || next.startMinimized !== current.startMinimized) {
      applyLoginItemSettings(next);
    }
  }

  setKeyMap(index: number, key: string): void {
    if (!Number.isInteger(index) || index < 0 || index > 11) return;
    if (!HARDWARE_KEYS.includes(key)) return;

    this.store.update((draft) => {
      const existing = draft.keyMap.indexOf(key);
      if (existing !== -1 && existing !== index) {
        draft.keyMap[existing] = draft.keyMap[index];
      }
      draft.keyMap[index] = key;
    });
  }

  profileAction(action: ProfileAction): void {
    if (!action || typeof action !== 'object') return;

    switch (action.type) {
      case 'create': {
        this.store.update((draft) => {
          const profile = createProfile(action.name ?? 'Nouveau profil', draft.profiles);
          draft.profiles.push(profile);
          draft.activeProfileId = profile.id;
        });
        break;
      }
      case 'rename': {
        const name = normalizeProfileName(action.name);
        if (!name) return;
        this.store.update((draft) => {
          const profile = draft.profiles.find((item) => item.id === action.id);
          if (!profile) return;
          profile.name = name;
          profile.updatedAt = new Date().toISOString();
        });
        break;
      }
      case 'duplicate': {
        this.store.update((draft) => {
          const source = draft.profiles.find((item) => item.id === action.id);
          if (!source) return;
          const copy = duplicateProfile(source, draft.profiles);
          draft.profiles.push(copy);
          draft.activeProfileId = copy.id;
        });
        break;
      }
      case 'delete': {
        if (this.store.get().profiles.length <= 1) {
          this.pushToast({ message: 'Au moins un profil doit être conservé.', tone: 'error' });
          return;
        }
        this.store.update((draft) => {
          const index = draft.profiles.findIndex((item) => item.id === action.id);
          if (index < 0) return;
          draft.profiles.splice(index, 1);
          if (draft.activeProfileId === action.id) {
            draft.activeProfileId = draft.profiles[0].id;
          }
        });
        break;
      }
      case 'select': {
        if (!this.store.get().profiles.some((item) => item.id === action.id)) return;
        this.store.update((draft) => {
          draft.activeProfileId = action.id;
        });
        break;
      }
      default:
        return;
    }
  }

  resetConfig(mode: 'defaults' | 'empty'): void {
    const config: RootConfig = mode === 'defaults' ? makeDefaultConfig() : makeEmptyConfig();
    this.store.replace(config);
    applyLoginItemSettings(config.settings);
  }

  async exportConfig(): Promise<ImportResult> {
    try {
      const options = {
        title: 'Exporter la configuration',
        defaultPath: path.join(app.getPath('documents'), 'arduinodeck-config.json'),
        filters: [{ name: 'Configuration ArduinoDeck', extensions: ['json'] }],
      };
      const result = this.mainWindow
        ? await dialog.showSaveDialog(this.mainWindow, options)
        : await dialog.showSaveDialog(options);
      if (result.canceled || !result.filePath) return { ok: false, canceled: true };
      this.store.exportTo(result.filePath);
      return { ok: true, path: result.filePath };
    } catch (error) {
      log.error('Export impossible', error);
      return { ok: false, error: error instanceof Error ? error.message : String(error) };
    }
  }

  async importConfig(): Promise<ImportResult> {
    try {
      const options = {
        title: 'Importer une configuration',
        properties: ['openFile' as const],
        filters: [{ name: 'Configuration ArduinoDeck', extensions: ['json'] }],
      };
      const result = this.mainWindow
        ? await dialog.showOpenDialog(this.mainWindow, options)
        : await dialog.showOpenDialog(options);
      if (result.canceled || !result.filePaths[0]) return { ok: false, canceled: true };

      const imported = this.store.importFrom(result.filePaths[0]);
      if (!imported.ok) return { ok: false, error: imported.error };
      applyLoginItemSettings(this.store.get().settings);
      this.updateTrayMenu();
      this.broadcastState();
      return { ok: true, path: result.filePaths[0] };
    } catch (error) {
      log.error('Import impossible', error);
      return { ok: false, error: error instanceof Error ? error.message : String(error) };
    }
  }

  listApplications(): Promise<InstalledApplication[]> {
    return listInstalledApplications();
  }

  async pickApplication(): Promise<InstalledApplication | null> {
    try {
      const options: OpenDialogOptions = {
        title: 'Choisir une application',
        properties: process.platform === 'darwin' ? ['openFile', 'openDirectory'] : ['openFile'],
        filters:
          process.platform === 'win32'
            ? [{ name: 'Applications', extensions: ['exe', 'lnk'] }]
            : undefined,
      };
      const result = this.mainWindow
        ? await dialog.showOpenDialog(this.mainWindow, options)
        : await dialog.showOpenDialog(options);
      if (result.canceled || !result.filePaths[0]) return null;

      return describeApplication(result.filePaths[0]);
    } catch (error) {
      log.error('Sélection d’application impossible', error);
      return null;
    }
  }

  async pickImage(): Promise<string | null> {
    try {
      const options = {
        title: 'Choisir une icône',
        properties: ['openFile' as const],
        filters: [{ name: 'Images', extensions: ['png', 'jpg', 'jpeg', 'webp', 'gif'] }],
      };
      const result = this.mainWindow
        ? await dialog.showOpenDialog(this.mainWindow, options)
        : await dialog.showOpenDialog(options);
      if (result.canceled || !result.filePaths[0]) return null;

      const file = result.filePaths[0];
      const buffer = fs.readFileSync(file);
      if (buffer.byteLength > 1_100_000) {
        this.pushToast({ message: 'Image trop lourde : 1,1 Mo maximum.', tone: 'error' });
        return null;
      }

      const ext = path.extname(file).toLowerCase();
      const mime =
        ext === '.png' ? 'image/png' : ext === '.webp' ? 'image/webp' : ext === '.gif' ? 'image/gif' : 'image/jpeg';
      return `data:${mime};base64,${buffer.toString('base64')}`;
    } catch (error) {
      log.error('Import d’image impossible', error);
      return null;
    }
  }

  async openDataFolder(): Promise<void> {
    try {
      const error = await shell.openPath(path.dirname(this.store.filePath()));
      if (error) throw new Error(error);
    } catch (error) {
      log.warn('Ouverture du dossier de configuration impossible', error);
    }
  }

  // ---------------------------------------------------------------------------
  // Barre système / zone de notification
  // ---------------------------------------------------------------------------

  private createTray(): void {
    try {
      let image = nativeImage.createFromPath(resourcePath('resources', 'app-icon.png'));
      if (image.isEmpty()) {
        log.warn('Icône applicative absente, icône de secours utilisée');
        image = nativeImage.createFromDataURL(TINY_PNG);
      }
      const size = process.platform === 'darwin' ? 18 : 16;
      this.tray = new Tray(image.resize({ width: size, height: size }));
      this.tray.setToolTip('ArduinoDeck');
      // Sur macOS, le menu contextuel s'ouvre automatiquement au clic.
      this.tray.on('click', () => {
        if (process.platform !== 'darwin') this.showMainWindow();
      });
      this.tray.on('double-click', () => this.showMainWindow());
    } catch (error) {
      log.error('Barre système indisponible', error);
    }
  }

  updateTrayMenu(): void {
    if (!this.tray) return;
    const config = this.store.get();
    const profileItems: MenuItemConstructorOptions[] = config.profiles.map((profile) => ({
      label: profile.name,
      type: 'radio',
      checked: profile.id === config.activeProfileId,
      click: () => this.profileAction({ type: 'select', id: profile.id }),
    }));

    const template: MenuItemConstructorOptions[] = [
      {
        label: this.status.running ? 'Écoute active — F13 à F24' : 'Écoute inactive',
        enabled: false,
      },
      { type: 'separator' },
      { label: 'Ouvrir ArduinoDeck', click: () => this.showMainWindow() },
      { label: 'Profil', submenu: profileItems },
      { type: 'separator' },
      { label: 'Quitter ArduinoDeck', click: () => this.quit() },
    ];

    this.tray.setContextMenu(Menu.buildFromTemplate(template));
    this.tray.setToolTip(
      `ArduinoDeck — ${this.status.running ? 'écoute active' : 'écoute inactive'} (${this.activeProfile().name})`,
    );
  }
}
