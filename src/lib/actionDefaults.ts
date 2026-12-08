import type { ActionConfig, ActionType } from '../../shared/types';

export function defaultAction(type: ActionType): ActionConfig {
  switch (type) {
    case 'media':
      return { type: 'media', command: 'playpause' };
    case 'volume':
      return { type: 'volume', command: 'up' };
    case 'mic':
      return { type: 'mic', command: 'toggle' };
    case 'shortcut':
      return { type: 'shortcut', chord: { mods: ['primary'], key: 'C' } };
    case 'app':
      return { type: 'app', path: '', args: '' };
    case 'url':
      return { type: 'url', url: '' };
  }
}
