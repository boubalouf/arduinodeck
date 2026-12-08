import { spawn, type ChildProcessWithoutNullStreams } from 'node:child_process';
import { existsSync } from 'node:fs';
import readline from 'node:readline';
import { log } from '../logger';
import { resourcePath } from '../utils/paths';

interface WorkerReply {
  ok: boolean;
  error?: string;
  volume?: number;
  muted?: boolean;
  micMuted?: boolean | null;
  pong?: boolean;
}

interface QueueItem {
  payload: Record<string, unknown>;
  resolve: (reply: WorkerReply) => void;
  reject: (error: Error) => void;
  timer: NodeJS.Timeout;
}

const TIMEOUT = 6000;

/**
 * Processus PowerShell persistant : l'interop CoreAudio et keybd_event sont
 * compilés une seule fois, ce qui rend volume et raccourcis quasi instantanés.
 * Les requêtes sont sérialisées dans une file pour ne jamais mélanger les réponses.
 */
export class WinWorker {
  private child: ChildProcessWithoutNullStreams | null = null;
  private queue: QueueItem[] = [];
  private active: QueueItem | null = null;
  private starting: Promise<void> | null = null;
  private disposed = false;

  async request(payload: Record<string, unknown>): Promise<WorkerReply> {
    await this.ensureStarted();
    return new Promise<WorkerReply>((resolve, reject) => {
      const item: QueueItem = {
        payload,
        resolve,
        reject,
        timer: setTimeout(() => {
          const index = this.queue.indexOf(item);
          const isActive = this.active === item;
          if (index >= 0) this.queue.splice(index, 1);
          if (isActive) {
            this.active = null;
            log.warn('Service Windows sans réponse, redémarrage');
            this.kill(new Error('Le service système Windows ne répond pas.'));
          }
          reject(new Error('Le service système Windows ne répond pas.'));
        }, TIMEOUT),
      };
      this.queue.push(item);
      this.pump();
    });
  }

  private ensureStarted(): Promise<void> {
    if (this.disposed) return Promise.reject(new Error('Service système arrêté.'));
    if (this.child) return Promise.resolve();
    if (this.starting) return this.starting;

    this.starting = new Promise<void>((resolve, reject) => {
      const script = resourcePath('resources', 'system', 'win-audio.ps1');
      if (!existsSync(script)) {
        reject(new Error(`Script système introuvable : ${script}`));
        return;
      }

      log.info('Démarrage du service audio Windows');
      const child = spawn(
        'powershell.exe',
        ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', script],
        { windowsHide: true, stdio: ['pipe', 'pipe', 'pipe'] },
      );
      this.child = child;

      readline.createInterface({ input: child.stdout }).on('line', (line) => {
        const trimmed = line.trim();
        if (!trimmed) return;
        let reply: WorkerReply;
        try {
          reply = JSON.parse(trimmed) as WorkerReply;
        } catch {
          log.warn('Réponse système illisible', trimmed.slice(0, 200));
          return;
        }
        this.handleReply(reply);
      });

      child.stderr.on('data', (chunk: Buffer) => {
        const message = chunk.toString().trim();
        if (message) log.warn('PowerShell stderr', message);
      });

      child.once('spawn', () => resolve());
      child.once('error', (error) => {
        this.child = null;
        this.failAll(new Error(`PowerShell a cessé de fonctionner : ${error.message}`));
        reject(new Error(`Impossible de lancer PowerShell : ${error.message}`));
      });
      child.once('exit', (code) => {
        if (this.child === child) {
          this.child = null;
          log.warn(`Service audio Windows arrêté (code ${code ?? 'inconnu'})`);
          this.failAll(new Error('Le service système Windows s’est arrêté.'));
        }
      });
    }).finally(() => {
      this.starting = null;
    });

    return this.starting;
  }

  private handleReply(reply: WorkerReply): void {
    const item = this.active;
    this.active = null;
    if (!item) return;
    clearTimeout(item.timer);
    if (reply.ok) {
      item.resolve(reply);
    } else {
      item.reject(new Error(reply.error || 'Erreur système Windows.'));
    }
    this.pump();
  }

  private pump(): void {
    if (this.active || !this.child) return;
    const item = this.queue.shift();
    if (!item) return;
    this.active = item;
    try {
      this.child.stdin.write(`${JSON.stringify(item.payload)}\n`);
    } catch (error) {
      this.active = null;
      clearTimeout(item.timer);
      item.reject(error instanceof Error ? error : new Error(String(error)));
    }
  }

  private failAll(error: Error): void {
    const items = [...this.queue, ...(this.active ? [this.active] : [])];
    this.queue = [];
    this.active = null;
    for (const item of items) {
      clearTimeout(item.timer);
      item.reject(error);
    }
  }

  dispose(): void {
    this.disposed = true;
    this.kill(new Error('Service système arrêté.'));
  }

  private kill(reason?: Error): void {
    const child: ChildProcessWithoutNullStreams | null = this.child;
    this.child = null;
    this.failAll(reason ?? new Error('Service système arrêté.'));
    if (!child) return;
    try {
      child.stdin.end();
      child.kill();
    } catch {
      /* déjà arrêté */
    }
  }
}
