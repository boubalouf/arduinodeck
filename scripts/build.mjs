import { build as viteBuild } from 'vite';
import { buildMacHelper } from './build-macos-helper.mjs';
import { buildMain } from './build-main.mjs';

buildMacHelper();
await buildMain();
await viteBuild();
console.log('Build terminé : dist/ + dist-electron/');
