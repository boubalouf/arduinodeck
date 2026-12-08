import { app, BrowserWindow, shell } from 'electron';
import path from 'node:path';
import { resourcePath } from './utils/paths';

export function preloadPath(): string {
  return path.join(__dirname, 'preload.js');
}

function loadRenderer(win: BrowserWindow, hash?: string): void {
  const devUrl = process.env.VITE_DEV_SERVER_URL;
  if (devUrl) {
    void win.loadURL(hash ? `${devUrl}#${hash}` : devUrl);
    return;
  }
  const index = path.join(app.getAppPath(), 'dist', 'index.html');
  if (hash) void win.loadFile(index, { hash });
  else void win.loadFile(index);
}

export function createMainWindow(): BrowserWindow {
  const win = new BrowserWindow({
    width: 1200,
    height: 820,
    minWidth: 1024,
    minHeight: 700,
    show: false,
    frame: false,
    backgroundColor: '#111111',
    title: 'ArduinoDeck',
    icon: resourcePath('resources', 'app-icon.png'),
    webPreferences: {
      preload: preloadPath(),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: false,
      spellcheck: false,
      backgroundThrottling: false,
    },
  });

  win.setMenuBarVisibility(false);
  win.setTitle('ArduinoDeck');

  win.webContents.setWindowOpenHandler(({ url }) => {
    if (/^https?:\/\//i.test(url)) void shell.openExternal(url);
    return { action: 'deny' };
  });
  if (!process.env.VITE_DEV_SERVER_URL) {
    win.webContents.on('will-navigate', (event) => event.preventDefault());
  }

  loadRenderer(win);
  return win;
}

export function createOsdWindow(): BrowserWindow {
  const win = new BrowserWindow({
    width: 380,
    height: 96,
    show: false,
    frame: false,
    transparent: true,
    backgroundColor: '#00000000',
    resizable: false,
    movable: false,
    minimizable: false,
    maximizable: false,
    fullscreenable: false,
    skipTaskbar: true,
    alwaysOnTop: true,
    focusable: false,
    hasShadow: false,
    webPreferences: {
      preload: preloadPath(),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: false,
      backgroundThrottling: false,
    },
  });

  win.setAlwaysOnTop(true, 'screen-saver');
  win.setIgnoreMouseEvents(true);
  win.setVisibleOnAllWorkspaces(true, { visibleOnFullScreen: true });
  loadRenderer(win, 'osd');
  return win;
}
