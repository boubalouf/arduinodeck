import { app, Menu } from 'electron';
import { registerIpc } from './ipc';
import { initLogger, log } from './logger';
import { AppRuntime } from './runtime';

let runtime: AppRuntime | null = null;

const gotLock = app.requestSingleInstanceLock();

if (!gotLock) {
  app.quit();
} else {
  app.on('second-instance', () => {
    runtime?.showMainWindow();
  });

  app.whenReady().then(() => {
    if (process.platform === 'win32') {
      app.setAppUserModelId('com.arduinodeck.app');
    }

    initLogger();
    runtime = new AppRuntime();
    registerIpc(runtime);
    runtime.start();

    app.on('activate', () => runtime?.showMainWindow());

    if (process.platform === 'darwin') {
      Menu.setApplicationMenu(
        Menu.buildFromTemplate([
          {
            label: 'ArduinoDeck',
            submenu: [
              { role: 'about' },
              { type: 'separator' },
              { role: 'hide' },
              { role: 'hideOthers' },
              { role: 'unhide' },
              { type: 'separator' },
              { role: 'quit' },
            ],
          },
          { role: 'editMenu' },
          { role: 'windowMenu' },
        ]),
      );
    } else {
      Menu.setApplicationMenu(null);
    }

    log.info('Fenêtre prête');
  });

  app.on('window-all-closed', () => {
    // ArduinoDeck reste actif en arrière-plan : l'écoute ne doit pas s'arrêter.
  });

  app.on('before-quit', () => {
    runtime?.shutdown();
  });
}
