import { UiohookKey, uIOhook } from 'uiohook-napi';
import { log } from '../logger';

const KEY_NAMES_BY_CODE = new Map<number, string>();
for (const [name, code] of Object.entries(UiohookKey)) {
  if (typeof code === 'number' && !KEY_NAMES_BY_CODE.has(code)) {
    KEY_NAMES_BY_CODE.set(code, name);
  }
}

export type KeyDownHandler = (keycode: number, keyName: string | null) => void;
export type KeyUpHandler = (keycode: number) => void;

export class KeyboardListener {
  private hooksAttached = false;
  private started = false;
  private downHandler: KeyDownHandler;
  private upHandler: KeyUpHandler;

  constructor(onKeyDown: KeyDownHandler, onKeyUp: KeyUpHandler) {
    this.downHandler = onKeyDown;
    this.upHandler = onKeyUp;
  }

  static keyName(keycode: number): string | null {
    return KEY_NAMES_BY_CODE.get(keycode) ?? null;
  }

  /** Code natif attendu par uiohook-napi pour une touche logique (ex. « F13 »). */
  static keycodeFor(name: string): number | null {
    const table = UiohookKey as unknown as Record<string, number>;
    const code = table[name];
    return typeof code === 'number' ? code : null;
  }

  get running(): boolean {
    return this.started;
  }

  start(): { ok: boolean; error?: string } {
    if (this.started) return { ok: true };
    try {
      if (!this.hooksAttached) {
        uIOhook.on('keydown', (event) => {
          try {
            this.downHandler(event.keycode, KeyboardListener.keyName(event.keycode));
          } catch (error) {
            log.error('Erreur de traitement clavier', error);
          }
        });
        uIOhook.on('keyup', (event) => {
          try {
            this.upHandler(event.keycode);
          } catch (error) {
            log.error('Erreur de traitement clavier', error);
          }
        });
        this.hooksAttached = true;
      }
      uIOhook.start();
      this.started = true;
      log.info('Écoute globale du clavier démarrée');
      return { ok: true };
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      log.error('Écoute globale du clavier impossible', error);
      return {
        ok: false,
        error: `Impossible de démarrer l’écoute du clavier. Sur macOS, autorisez ArduinoDeck dans Confidentialité et sécurité › Accessibilité, puis relancez l’application. (${message})`,
      };
    }
  }

  stop(): void {
    if (!this.started) return;
    try {
      uIOhook.stop();
      log.info('Écoute globale du clavier arrêtée');
    } catch (error) {
      log.warn('Arrêt de l’écoute clavier en erreur', error);
    }
    this.started = false;
  }
}
