import { ipcMain } from 'electron';
import type { AppSettings, ButtonConfig, ProfileAction } from '../shared/types';
import type { AppRuntime } from './runtime';

export function registerIpc(runtime: AppRuntime): void {
  ipcMain.handle('state:get', () => runtime.getState());

  ipcMain.handle('button:update', (_event, buttonId: string, patch: Partial<ButtonConfig>) => {
    runtime.updateButton(String(buttonId), patch ?? {});
    return runtime.getState();
  });

  ipcMain.handle('button:move', (_event, from: number, to: number) => {
    runtime.moveButton(Number(from), Number(to));
    return runtime.getState();
  });

  ipcMain.handle('settings:update', (_event, patch: Partial<AppSettings>) => {
    runtime.updateSettings(patch ?? {});
    return runtime.getState();
  });

  ipcMain.handle('keymap:set', (_event, index: number, key: string) => {
    runtime.setKeyMap(Number(index), String(key));
    return runtime.getState();
  });

  ipcMain.handle('profile:action', (_event, action: ProfileAction) => {
    runtime.profileAction(action);
    return runtime.getState();
  });

  ipcMain.handle('action:test', (_event, action: unknown) => runtime.testAction(action));

  ipcMain.handle('hardware:test', (_event, enabled: boolean) => {
    runtime.setHardwareTest(enabled === true);
  });

  ipcMain.handle('permission:request', () => runtime.requestPermission());

  ipcMain.handle('permission:open', (_event, pane: 'accessibility' | 'input-monitoring') => {
    return runtime.openPermissionSettings(pane === 'input-monitoring' ? 'input-monitoring' : 'accessibility');
  });

  ipcMain.handle('config:export', () => runtime.exportConfig());
  ipcMain.handle('config:import', () => runtime.importConfig());

  ipcMain.handle('config:reset', (_event, mode: 'defaults' | 'empty') => {
    runtime.resetConfig(mode === 'empty' ? 'empty' : 'defaults');
    return runtime.getState();
  });

  ipcMain.handle('applications:list', () => runtime.listApplications());
  ipcMain.handle('dialog:pickApp', () => runtime.pickApplication());
  ipcMain.handle('dialog:pickImage', () => runtime.pickImage());
  ipcMain.handle('app:openDataFolder', () => runtime.openDataFolder());
  ipcMain.handle('audio:get', () => runtime.readAudioNow());

  ipcMain.on('window:minimize', () => runtime.minimizeWindow());
  ipcMain.on('window:close', () => runtime.closeWindow());
  ipcMain.on('app:quit', () => runtime.quit());
}
