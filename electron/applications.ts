import { app, shell } from 'electron';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import type { InstalledApplication } from '../shared/types';
import { log } from './logger';

const MAX_ICON_CHARS = 1_500_000;
const MAX_APPLICATIONS = 400;
const LIST_TTL_MS = 60_000;

const iconCache = new Map<string, string | null>();
let listCache: { at: number; items: InstalledApplication[] } | null = null;

/** Lit l'icône associée à un fichier et la convertit en data URL PNG. */
export async function readApplicationIcon(target: string): Promise<string | null> {
  const key = path.resolve(target);
  if (iconCache.has(key)) return iconCache.get(key) ?? null;

  try {
    const image = await app.getFileIcon(key, { size: 'large' });
    if (image.isEmpty()) {
      iconCache.set(key, null);
      return null;
    }
    const dataUrl = `data:image/png;base64,${image.toPNG().toString('base64')}`;
    const value = dataUrl.length <= MAX_ICON_CHARS ? dataUrl : null;
    iconCache.set(key, value);
    return value;
  } catch (error) {
    log.warn(`Icône indisponible pour ${target}`, error);
    iconCache.set(key, null);
    return null;
  }
}

export function applicationDisplayName(file: string): string {
  return path.basename(file).replace(/\.(exe|lnk|app)$/i, '');
}

function shouldSkip(name: string): boolean {
  return /^(uninstall|désinstaller|desinstaller)\b/i.test(name) || !name.trim();
}

/** Raccourci Windows : récupère l'exécutable cible pour obtenir un logo net, sans flèche. */
function iconSource(file: string): string {
  if (process.platform !== 'win32' || !file.toLowerCase().endsWith('.lnk')) return file;
  try {
    const details = shell.readShortcutLink(file);
    if (details.target && fs.existsSync(details.target)) return details.target;
  } catch {
    /* raccourci spécial (MSI, UWP) : on garde le fichier d'origine */
  }
  return file;
}

export async function describeApplication(file: string): Promise<InstalledApplication> {
  return {
    path: file,
    name: applicationDisplayName(file),
    icon: await readApplicationIcon(iconSource(file)),
  };
}

function collectShortcuts(dir: string, depth: number, output: string[]): void {
  let entries: fs.Dirent[];
  try {
    entries = fs.readdirSync(dir, { withFileTypes: true });
  } catch {
    return;
  }

  for (const entry of entries) {
    if (entry.name.startsWith('.')) continue;
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      if (depth > 0) collectShortcuts(full, depth - 1, output);
    } else if (entry.isFile() && entry.name.toLowerCase().endsWith('.lnk')) {
      output.push(full);
    }
  }
}

function collectBundles(dir: string, depth: number, output: string[]): void {
  let entries: fs.Dirent[];
  try {
    entries = fs.readdirSync(dir, { withFileTypes: true });
  } catch {
    return;
  }

  for (const entry of entries) {
    if (entry.name.startsWith('.')) continue;
    const full = path.join(dir, entry.name);
    if (!entry.isDirectory()) continue;
    if (entry.name.toLowerCase().endsWith('.app')) {
      output.push(full);
    } else if (depth > 0) {
      collectBundles(full, depth - 1, output);
    }
  }
}

function installedPaths(): string[] {
  const files: string[] = [];

  if (process.platform === 'win32') {
    const programData = process.env.ProgramData ?? 'C:\\ProgramData';
    const appData =
      process.env.APPDATA ?? path.join(os.homedir(), 'AppData', 'Roaming');
    collectShortcuts(path.join(programData, 'Microsoft', 'Windows', 'Start Menu', 'Programs'), 5, files);
    collectShortcuts(path.join(appData, 'Microsoft', 'Windows', 'Start Menu', 'Programs'), 5, files);
  } else if (process.platform === 'darwin') {
    collectBundles('/Applications', 2, files);
    collectBundles('/System/Applications', 2, files);
    collectBundles(path.join(os.homedir(), 'Applications'), 2, files);
  }

  return files.slice(0, MAX_APPLICATIONS);
}

/**
 * Liste les applications visibles dans le menu Démarrer (Windows) ou le dossier
 * Applications (macOS). Le résultat et les icônes sont mis en cache brièvement.
 */
export async function listInstalledApplications(): Promise<InstalledApplication[]> {
  if (listCache && Date.now() - listCache.at < LIST_TTL_MS) return listCache.items;

  const unique = new Map<string, string>();
  for (const file of installedPaths()) {
    const name = applicationDisplayName(file);
    if (shouldSkip(name)) continue;
    const key = name.toLocaleLowerCase('fr');
    if (!unique.has(key)) unique.set(key, file);
  }

  const items = await Promise.all([...unique.values()].map((file) => describeApplication(file)));
  items.sort((a, b) => a.name.localeCompare(b.name, 'fr', { sensitivity: 'base' }));

  listCache = { at: Date.now(), items };
  return items;
}
