import type { BrowserWindow } from 'electron';
import { screen } from 'electron';
import type { AppSettings, OsdPayload } from '../shared/types';
import type { createOsdWindow } from './windows';
import { log } from './logger';

const WIDTH = 380;
const HEIGHT = 96;
const DURATION = 1500;

/**
 * OSD discret : fenêtre transparente, non focusable, cliquable à travers.
 * Une seule instance réutilisée, masquée après 1,5 s.
 */
export class OsdManager {
  private win: BrowserWindow | null = null;
  private ready = false;
  private pending: OsdPayload | null = null;
  private timer: NodeJS.Timeout | null = null;

  constructor(
    private readonly getSettings: () => AppSettings,
    private readonly factory: typeof createOsdWindow,
  ) {}

  show(payload: OsdPayload): void {
    if (!this.getSettings().showOsd) return;
    try {
      const win = this.ensureWindow();
      if (!win) return;
      if (!this.ready) {
        this.pending = payload;
        return;
      }
      win.webContents.send('osd:show', payload);
      this.position();
      win.showInactive();
      if (this.timer) clearTimeout(this.timer);
      this.timer = setTimeout(() => {
        this.timer = null;
        if (this.win && !this.win.isDestroyed()) this.win.hide();
      }, DURATION);
    } catch (error) {
      log.warn('Affichage OSD impossible', error);
    }
  }

  private ensureWindow(): BrowserWindow | null {
    if (this.win && !this.win.isDestroyed()) return this.win;

    const win = this.factory();
    this.win = win;
    this.ready = false;

    win.webContents.once('did-finish-load', () => {
      this.ready = true;
      if (this.pending) {
        const payload = this.pending;
        this.pending = null;
        this.show(payload);
      }
    });

    win.on('closed', () => {
      this.win = null;
      this.ready = false;
    });

    return win;
  }

  private position(): void {
    if (!this.win) return;
    const display = screen.getPrimaryDisplay();
    const { x, y, width, height } = display.workArea;
    const isMac = process.platform === 'darwin';
    const posX = Math.round(isMac ? x + (width - WIDTH) / 2 : x + width - WIDTH - 24);
    const posY = Math.round(y + height - HEIGHT - (isMac ? 44 : 24));
    this.win.setBounds({ x: posX, y: posY, width: WIDTH, height: HEIGHT });
  }

  destroy(): void {
    if (this.timer) clearTimeout(this.timer);
    this.timer = null;
    if (this.win && !this.win.isDestroyed()) this.win.destroy();
    this.win = null;
  }
}
