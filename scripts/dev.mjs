import { createServer } from 'vite';
import { context } from 'esbuild';
import { spawn } from 'node:child_process';
import electronPath from 'electron';

const server = await createServer({ server: { port: 5273, strictPort: true } });
await server.listen();
server.printUrls();

const common = {
  bundle: true,
  platform: 'node',
  target: 'node22',
  format: 'cjs',
  external: ['electron', 'uiohook-napi'],
  sourcemap: true,
  define: { 'process.env.NODE_ENV': '"development"' },
  logLevel: 'warning',
};

const mainContext = await context({ ...common, entryPoints: ['electron/main.ts'], outfile: 'dist-electron/main.js' });
const preloadContext = await context({ ...common, entryPoints: ['electron/preload.ts'], outfile: 'dist-electron/preload.js' });
await Promise.all([mainContext.rebuild(), preloadContext.rebuild()]);
await Promise.all([mainContext.watch(), preloadContext.watch()]);

const child = spawn(electronPath, ['.'], {
  stdio: 'inherit',
  env: { ...process.env, VITE_DEV_SERVER_URL: 'http://localhost:5273', NODE_ENV: 'development' },
});

let closing = false;
async function shutdown(code = 0) {
  if (closing) return;
  closing = true;
  try {
    await Promise.all([mainContext.dispose(), preloadContext.dispose()]);
    await server.close();
  } finally {
    process.exit(code);
  }
}

child.on('close', (code) => shutdown(code ?? 0));
process.on('SIGINT', () => {
  child.kill();
  shutdown(0);
});
