import { contextBridge, ipcRenderer, type IpcRendererEvent } from 'electron';
import type {
  AppSettings,
  AppState,
  ArduinoDeckApi,
  AudioState,
  ButtonConfig,
  ButtonFireEvent,
  HardwareKeyEvent,
  OsdPayload,
  ProfileAction,
  ToastPayload,
} from '../shared/types';

function subscribe<T>(channel: string) {
  return (callback: (payload: T) => void): (() => void) => {
    const listener = (_event: IpcRendererEvent, payload: T) => callback(payload);
    ipcRenderer.on(channel, listener);
    return () => {
      ipcRenderer.removeListener(channel, listener);
    };
  };
}

const api: ArduinoDeckApi = {
  getState: () => ipcRenderer.invoke('state:get'),
  updateButton: (buttonId: string, patch: Partial<ButtonConfig>) =>
    ipcRenderer.invoke('button:update', buttonId, patch),
  moveButton: (fromIndex: number, toIndex: number) =>
    ipcRenderer.invoke('button:move', fromIndex, toIndex),
  updateSettings: (patch: Partial<AppSettings>) => ipcRenderer.invoke('settings:update', patch),
  setKeyMap: (index: number, key: string) => ipcRenderer.invoke('keymap:set', index, key),
  profileAction: (action: ProfileAction) => ipcRenderer.invoke('profile:action', action),
  testAction: (action) => ipcRenderer.invoke('action:test', action),
  setHardwareTest: (enabled: boolean) => ipcRenderer.invoke('hardware:test', enabled),
  requestPermission: () => ipcRenderer.invoke('permission:request'),
  openPermissionSettings: (pane) => ipcRenderer.invoke('permission:open', pane),
  exportConfig: () => ipcRenderer.invoke('config:export'),
  importConfig: () => ipcRenderer.invoke('config:import'),
  resetConfig: (mode) => ipcRenderer.invoke('config:reset', mode),
  listApplications: () => ipcRenderer.invoke('applications:list'),
  pickApplication: () => ipcRenderer.invoke('dialog:pickApp'),
  pickImage: () => ipcRenderer.invoke('dialog:pickImage'),
  minimizeWindow: () => ipcRenderer.send('window:minimize'),
  closeWindow: () => ipcRenderer.send('window:close'),
  quitApp: () => ipcRenderer.send('app:quit'),
  openDataFolder: () => ipcRenderer.invoke('app:openDataFolder'),
  readAudioState: () => ipcRenderer.invoke('audio:get'),
  onState: subscribe<AppState>('state:changed'),
  onButtonFired: subscribe<ButtonFireEvent>('button:fired'),
  onHardwareKey: subscribe<HardwareKeyEvent>('hardware:key'),
  onOsd: subscribe<OsdPayload>('osd:show'),
  onToast: subscribe<ToastPayload>('toast:show'),
  onAudio: subscribe<AudioState | null>('audio:state'),
};

contextBridge.exposeInMainWorld('arduinodeck', api);
