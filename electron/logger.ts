import { app } from 'electron';
import fs from 'node:fs';
import path from 'node:path';

let stream: fs.WriteStream | null = null;
let logFile: string | null = null;

export function initLogger(): void {
  try {
    const dir = path.join(app.getPath('userData'), 'logs');
    fs.mkdirSync(dir, { recursive: true });
    logFile = path.join(dir, 'arduinodeck.log');

    if (fs.existsSync(logFile) && fs.statSync(logFile).size > 2_000_000) {
      fs.renameSync(logFile, path.join(dir, 'arduinodeck.previous.log'));
    }
    stream = fs.createWriteStream(logFile, { flags: 'a' });
  } catch (error) {
    console.error('Journal indisponible', error);
  }

  process.on('uncaughtException', (error) => {
    log.error('Exception non interceptée', error);
  });
  process.on('unhandledRejection', (reason) => {
    log.error('Promesse rejetée', reason);
  });
}

export function logFilePath(): string | null {
  return logFile;
}

function serialize(meta: unknown): string {
  if (meta === undefined) return '';
  if (meta instanceof Error) return ` ${meta.stack ?? meta.message}`;
  try {
    return ` ${JSON.stringify(meta)}`;
  } catch {
    return ` ${String(meta)}`;
  }
}

function write(level: 'INFO' | 'WARN' | 'ERROR', message: string, meta?: unknown): void {
  const line = `${new Date().toISOString()} [${level}] ${message}${serialize(meta)}`;
  if (level === 'ERROR') console.error(line);
  else if (level === 'WARN') console.warn(line);
  else console.log(line);
  stream?.write(`${line}\n`);
}

export const log = {
  info: (message: string, meta?: unknown) => write('INFO', message, meta),
  warn: (message: string, meta?: unknown) => write('WARN', message, meta),
  error: (message: string, meta?: unknown) => write('ERROR', message, meta),
};
