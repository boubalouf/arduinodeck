import { appHandler } from './app';
import { mediaHandler } from './media';
import { micHandler } from './mic';
import { ActionRegistry } from './registry';
import { shortcutHandler } from './shortcut';
import { urlHandler } from './url';
import { volumeHandler } from './volume';

export function createActionRegistry(): ActionRegistry {
  const registry = new ActionRegistry();
  registry.register(mediaHandler);
  registry.register(volumeHandler);
  registry.register(micHandler);
  registry.register(shortcutHandler);
  registry.register(appHandler);
  registry.register(urlHandler);
  return registry;
}
