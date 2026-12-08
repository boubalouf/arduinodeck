import { app } from 'electron';
import fs from 'node:fs';
import path from 'node:path';
import { repairConfig } from '../../shared/config';
import { makeDefaultConfig } from '../../shared/defaults';
import type { RootConfig } from '../../shared/types';
import { log } from '../logger';

/**
 * Persistance locale atomique : écriture dans un fichier temporaire puis
 * renommage, avec copie de secours et quarantaine en cas de corruption.
 */
export class ConfigStore {
  private readonly file: string;
  private readonly backupFile: string;
  private readonly dir: string;
  private data: RootConfig;
  private listeners = new Set<(config: RootConfig) => void>();
  private saveTimer: NodeJS.Timeout | null = null;

  constructor() {
    this.dir = app.getPath('userData');
    fs.mkdirSync(this.dir, { recursive: true });
    this.file = path.join(this.dir, 'config.json');
    this.backupFile = path.join(this.dir, 'config.backup.json');
    this.data = this.load();
  }

  private load(): RootConfig {
    if (!fs.existsSync(this.file)) {
      const config = makeDefaultConfig();
      this.data = config;
      this.saveNow();
      return config;
    }

    try {
      const parsed: unknown = JSON.parse(fs.readFileSync(this.file, 'utf8'));
      const { config, warnings } = repairConfig(parsed);
      warnings.forEach((warning) => log.warn(`Configuration : ${warning}`));
      return config;
    } catch (error) {
      log.error('Fichier de configuration illisible', error);
      this.quarantine();
      try {
        if (fs.existsSync(this.backupFile)) {
          const parsed: unknown = JSON.parse(fs.readFileSync(this.backupFile, 'utf8'));
          const { config } = repairConfig(parsed);
          log.info('Configuration restaurée depuis la sauvegarde de secours');
          return config;
        }
      } catch {
        log.warn('Sauvegarde de secours inutilisable');
      }
      return makeDefaultConfig();
    }
  }

  private quarantine(): void {
    try {
      const target = path.join(this.dir, `config.corrupt-${Date.now()}.json`);
      fs.copyFileSync(this.file, target);
      log.warn(`Configuration corrompue conservée : ${target}`);
    } catch {
      /* rien de plus à faire */
    }
  }

  get(): RootConfig {
    return this.data;
  }

  filePath(): string {
    return this.file;
  }

  onChange(listener: (config: RootConfig) => void): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  private emit(): void {
    for (const listener of this.listeners) {
      try {
        listener(this.data);
      } catch (error) {
        log.error('Erreur dans un abonné de configuration', error);
      }
    }
  }

  update(mutator: (draft: RootConfig) => void): RootConfig {
    const draft = structuredClone(this.data);
    mutator(draft);
    const { config, warnings } = repairConfig(draft);
    warnings.forEach((warning) => log.warn(`Configuration : ${warning}`));
    this.data = config;
    this.scheduleSave();
    this.emit();
    return this.data;
  }

  replace(raw: unknown): { config: RootConfig; warnings: string[] } {
    const { config, warnings } = repairConfig(raw);
    this.data = config;
    this.saveNow();
    this.emit();
    return { config, warnings };
  }

  exportTo(target: string): void {
    fs.writeFileSync(target, JSON.stringify(this.data, null, 2), 'utf8');
    log.info(`Configuration exportée vers ${target}`);
  }

  importFrom(source: string): { ok: boolean; error?: string; warnings: string[] } {
    try {
      const parsed: unknown = JSON.parse(fs.readFileSync(source, 'utf8'));
      if (fs.existsSync(this.file)) {
        fs.copyFileSync(this.file, path.join(this.dir, 'config.before-import.json'));
      }
      const { warnings } = this.replace(parsed);
      log.info(`Configuration importée depuis ${source}`);
      return { ok: true, warnings };
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      log.error('Import de configuration impossible', error);
      return { ok: false, error: message, warnings: [] };
    }
  }

  private scheduleSave(): void {
    if (this.saveTimer) clearTimeout(this.saveTimer);
    this.saveTimer = setTimeout(() => {
      this.saveTimer = null;
      this.saveNow();
    }, 200);
  }

  flush(): void {
    if (this.saveTimer) {
      clearTimeout(this.saveTimer);
      this.saveTimer = null;
    }
    this.saveNow();
  }

  private saveNow(): void {
    try {
      fs.mkdirSync(this.dir, { recursive: true });
      const tmp = `${this.file}.tmp`;
      fs.writeFileSync(tmp, JSON.stringify(this.data, null, 2), 'utf8');
      if (fs.existsSync(this.file)) {
        try {
          fs.copyFileSync(this.file, this.backupFile);
        } catch {
          /* copie de secours facultative */
        }
      }
      fs.renameSync(tmp, this.file);
    } catch (error) {
      log.error('Écriture de configuration impossible', error);
    }
  }
}
