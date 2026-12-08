import { app } from 'electron';
import type { AppSettings } from '../shared/types';
import { log } from './logger';

/** Synchronise le lancement au démarrage avec les préférences. */
export function applyLoginItemSettings(settings: AppSettings): void {
  if (!app.isPackaged) {
    log.info('Démarrage automatique ignoré en mode développement');
    return;
  }
  try {
    if (process.platform === 'win32') {
      app.setLoginItemSettings({
        openAtLogin: settings.launchAtLogin,
        path: process.execPath,
        args: ['--hidden'],
      });
    } else if (process.platform === 'darwin') {
      app.setLoginItemSettings({ openAtLogin: settings.launchAtLogin });
    }
  } catch (error) {
    log.warn('Réglage du démarrage automatique impossible', error);
  }
}
