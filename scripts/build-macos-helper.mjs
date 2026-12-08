import { execFileSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

export function buildMacHelper() {
  if (process.platform !== 'darwin') {
    console.log('[mac] helper multimédias ignoré (plateforme non macOS)');
    return;
  }

  try {
    fs.mkdirSync('native/macos/bin', { recursive: true });
    execFileSync('swiftc', ['-O', '-o', 'native/macos/bin/mediakey', 'native/macos/mediakey.swift'], {
      stdio: 'inherit',
    });
    console.log('[mac] helper touches multimédias compilé → native/macos/bin/mediakey');
  } catch (error) {
    console.warn('[mac] compilation du helper impossible, repli AppleScript :', error.message);
  }
}

const invokedDirectly =
  process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url);

if (invokedDirectly) buildMacHelper();
