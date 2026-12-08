import { app } from 'electron';
import path from 'node:path';

/** Résout une ressource embarquée (dev : racine du projet, packagé : resources/). */
export function resourcePath(...segments: string[]): string {
  const base = app.isPackaged ? process.resourcesPath : app.getAppPath();
  return path.join(base, ...segments);
}

export function rendererIndexPath(): string {
  return path.join(app.getAppPath(), 'dist', 'index.html');
}
